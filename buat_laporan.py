#!/usr/bin/env python3
"""
Buat laporan.js (Neraca Lajur + Rugi-Laba) dari file Excel, untuk tab "Laporan" di aplikasi.

Dijalankan oleh pengurus DI KOMPUTER (bukan di GitHub), supaya file Excel tidak ikut ter-upload:
  pip install openpyxl cryptography pillow
  python3 buat_laporan.py 2026.xlsm

Hasilnya: laporan.js (terenkripsi dengan kata sandi admin). Upload laporan.js ke GitHub
bersama index.html. Hanya admin yang bisa membukanya.

Catatan:
  * Buka file Excel, biarkan terhitung, lalu SIMPAN dulu (Ctrl+S) sebelum menjalankan skrip ini.
    Skrip membaca angka yang tersimpan di Excel, bukan menghitung ulang.
  * Kata sandi admin harus sama dengan yang dipakai di "Tambah akun admin".
  * data.js harus sudah punya akun admin dan berada di folder yang sama (atau pakai --data).
"""
import argparse, base64, datetime, getpass, hashlib, json, mimetypes, os, posixpath, re, sys, warnings, zipfile
import xml.etree.ElementTree as ET
from decimal import Decimal, ROUND_HALF_UP

warnings.filterwarnings("ignore")
import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.styles.colors import COLOR_INDEX
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

try:
    from PIL import ImageFont
except Exception:  # pillow opsional, hanya untuk mengukur teks
    ImageFont = None

ITER = 200000
EMU = 9525  # EMU per piksel

# (nama sheet, area yang dicetak) -- area sama dengan print area di Excel
LAPORAN = [
    ("N Lajur", "A2:P42", "Neraca Lajur"),
    ("Rugi-Laba", "A1:D29", "Rugi-Laba"),
]

NS = {
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
}

b64e = lambda b: base64.b64encode(b).decode()
b64d = lambda s: base64.b64decode(s)


# ---------------------------------------------------------------- ukuran teks
FONT_FILES = {
    "arial": (["arial.ttf", "LiberationSans-Regular.ttf", "Arial.ttf"], ["arialbd.ttf", "LiberationSans-Bold.ttf", "Arial Bold.ttf"]),
    "calibri": (["calibri.ttf", "Carlito-Regular.ttf"], ["calibrib.ttf", "Carlito-Bold.ttf"]),
    "cambria": (["cambria.ttc", "Caladea-Regular.ttf"], ["cambriab.ttf", "Caladea-Bold.ttf"]),
}
_fc = {}


def _font(name, px, bold):
    key = (name.lower(), round(px), bold)
    if key in _fc:
        return _fc[key]
    f = None
    if ImageFont:
        fam = FONT_FILES.get(name.lower(), FONT_FILES["arial"])
        for fn in fam[1 if bold else 0]:
            try:
                f = ImageFont.truetype(fn, max(1, round(px)))
                break
            except Exception:
                continue
    _fc[key] = f
    return f


def text_px(txt, name, pt, bold):
    px = pt * 96 / 72
    f = _font(name or "Arial", px, bold)
    if f:
        return f.getlength(txt)
    return len(txt) * px * (0.58 if bold else 0.53)


# ---------------------------------------------------------------- format angka (gaya Indonesia)
def _group(n, dec, thou):
    d = Decimal(repr(n)).quantize(Decimal(1).scaleb(-dec), ROUND_HALF_UP)
    s = f"{d:f}"
    ip, _, fp = s.partition(".")
    if thou:
        ip = f"{int(ip):,}".replace(",", ".")
    return ip + ("," + fp if dec else "")


def render_number(v, nf):
    if nf == "General":
        if float(v).is_integer():
            return str(int(v))
        return ("%.10g" % v).replace(".", ",")
    secs = nf.split(";")
    if v > 0 or len(secs) == 1:
        sec, val = secs[0], abs(v) if len(secs) > 1 else v
        if len(secs) == 1 and v < 0:
            sec, val = "-" + secs[0], abs(v)
    elif v < 0:
        sec, val = (secs[1] if len(secs) > 1 else "-" + secs[0]), abs(v)
    else:
        sec, val = (secs[2] if len(secs) > 2 else secs[0]), 0
    pct = "%" in sec
    if pct:
        val = val * 100
    m = re.search(r"[#0?][#0?,]*(?:\.[0#?]+)?", sec)
    out = sec
    if m:
        ph = m.group(0)
        dec = len(ph.split(".")[1]) if "." in ph else 0
        num = _group(val, dec, "," in ph)
        out = sec[: m.start()] + num + sec[m.end():]
    out = re.sub(r"_(.)", "\u2005", out)       # spasi selebar karakter berikutnya
    out = re.sub(r"\*(.)", "", out)            # karakter pengisi
    out = out.replace("\\", "").replace('"', "")
    return out


def display(v, nf):
    """Kembalikan (teks tampil, apakah angka)."""
    if v is None:
        return "", False
    if isinstance(v, bool):
        return ("BENAR" if v else "SALAH"), False
    if isinstance(v, (int, float)):
        return render_number(v, nf or "General"), True
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%d/%m/%Y"), False
    return str(v), False


# ---------------------------------------------------------------- gaya sel
FAM = {
    "arial": "'Arial','Liberation Sans',Helvetica,sans-serif",
    "calibri": "'Calibri','Carlito','Segoe UI',Arial,sans-serif",
    "cambria": "'Cambria','Caladea',Georgia,serif",
}
BSTYLE = {
    "thin": "1px solid", "hair": "1px dotted", "medium": "2px solid", "thick": "3px solid",
    "double": "3px double", "dashed": "1px dashed", "dotted": "1px dotted",
    "mediumDashed": "2px dashed", "dashDot": "1px dashed", "mediumDashDot": "2px dashed",
    "dashDotDot": "1px dashed", "mediumDashDotDot": "2px dashed", "slantDashDot": "2px dashed",
}


def color_hex(c):
    if c is None:
        return None
    try:
        if c.type == "rgb" and isinstance(c.rgb, str) and len(c.rgb) == 8:
            return "#" + c.rgb[2:]
        if c.type == "indexed" and c.indexed is not None and c.indexed < len(COLOR_INDEX):
            rgb = COLOR_INDEX[c.indexed]
            if isinstance(rgb, str) and len(rgb) == 8:
                return "#" + rgb[2:]
    except Exception:
        pass
    return None


def border_css(side, b):
    if b is None or not b.style or b.style not in BSTYLE:
        return ""
    return f"border-{side}:{BSTYLE[b.style]} {color_hex(b.color) or '#000'};"


def style_css(cell, is_num, merge_borders=None, scale=1.0):
    f, al = cell.font, cell.alignment
    fam = FAM.get((f.name or "Arial").lower(), "'" + str(f.name).replace("'", "") + "',Arial,sans-serif")
    css = f"font-family:{fam};font-size:{(f.sz or 11) * scale:.2f}pt;"
    if f.b:
        css += "font-weight:700;"
    if f.i:
        css += "font-style:italic;"
    if f.u:
        css += "text-decoration:underline;"
    fc = color_hex(f.color)
    if fc and fc.lower() != "#000000":
        css += f"color:{fc};"
    h = al.horizontal
    if h in ("center", "centerContinuous"):
        css += "text-align:center;"
    elif h == "right" or (h in (None, "general") and is_num):
        css += "text-align:right;"
    else:
        css += "text-align:left;"
    v = al.vertical
    css += "vertical-align:" + {"top": "top", "center": "middle"}.get(v, "bottom") + ";"
    css += "white-space:normal;word-break:break-word;" if al.wrap_text else "white-space:pre;"
    pad_l = 2 + (al.indent or 0) * 9
    css += f"padding:0 2px 0 {pad_l}px;overflow:hidden;line-height:1.1;"
    if cell.fill and cell.fill.fill_type == "solid":
        fg = color_hex(cell.fill.fgColor)
        if fg and fg.lower() not in ("#ffffff",):
            css += f"background:{fg};"
    bd = cell.border
    sides = merge_borders or {"top": bd.top, "right": bd.right, "bottom": bd.bottom, "left": bd.left}
    for s in ("top", "right", "bottom", "left"):
        css += border_css(s, sides[s])
    return css


# ---------------------------------------------------------------- geometri
class Geo:
    def __init__(self, ws):
        self.ws = ws
        sf = ws.sheet_format
        dw = sf.defaultColWidth or 9.140625
        self.dcol = round(dw * 7)
        self.drow = (sf.defaultRowHeight or 12.75) * 96 / 72
        self.cols = {}
        for d in ws.column_dimensions.values():
            if d.min and d.max:
                for i in range(d.min, min(d.max, 400) + 1):
                    self.cols[i] = 0 if d.hidden else round((d.width or dw) * 7)

    def col(self, i):
        return self.cols.get(i, self.dcol)

    def row(self, r, auto=None):
        d = self.ws.row_dimensions.get(r)
        if d is not None and d.hidden:
            return 0
        if d is not None and d.height:
            return round(d.height * 96 / 72)
        return round(max(self.drow, auto or 0))

    def x(self, c0):  # tepi kiri kolom (indeks 0) dalam piksel
        return sum(self.col(i) for i in range(1, c0 + 1))

    def y(self, r0):
        return sum(self.row(i) for i in range(1, r0 + 1))


# ---------------------------------------------------------------- gambar & coretan tanda tangan
def sheet_drawing(zf, sheet_name):
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rid = None
    for s in wb.find("m:sheets", NS):
        if s.get("name") == sheet_name:
            rid = s.get("{%s}id" % NS["r"])
    if not rid:
        return None, None
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target = next(r.get("Target") for r in rels if r.get("Id") == rid)
    sp = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
    rp = posixpath.join(posixpath.dirname(sp), "_rels", posixpath.basename(sp) + ".rels")
    if rp not in zf.namelist():
        return None, None
    for r in ET.fromstring(zf.read(rp)):
        if r.get("Type", "").endswith("/drawing"):
            t = r.get("Target")
            dp = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(sp), t))
            return dp, zf
    return None, None


def stroke_of(sp):
    ln = sp.find("xdr:spPr/a:ln", NS)
    w = int(ln.get("w", 12700)) / EMU if ln is not None else 1.33
    col = "#404040"
    if ln is not None:
        sf = ln.find("a:solidFill", NS)
        if sf is not None:
            c = sf[0]
            if c.tag.endswith("srgbClr"):
                col = "#" + c.get("val")
            elif c.tag.endswith("schemeClr"):
                base = {"tx1": 0, "dk1": 0, "bg1": 255, "lt1": 255}.get(c.get("val"), 0)
                mod = off = None
                for ch in c:
                    if ch.tag.endswith("lumMod"):
                        mod = int(ch.get("val")) / 100000
                    if ch.tag.endswith("lumOff"):
                        off = int(ch.get("val")) / 100000
                lum = base / 255
                lum = lum * (mod if mod is not None else 1) + (off or 0)
                g = max(0, min(255, round(lum * 255)))
                col = "#%02x%02x%02x" % (g, g, g)
    return col, round(w, 2)


def sp_path(sp, tf):
    """Ubah satu bentuk bebas (freeform) menjadi path SVG. tf: pemetaan titik ke ruang grup induk."""
    xf = sp.find("xdr:spPr/a:xfrm", NS)
    if xf is None:
        return None
    off, ext = xf.find("a:off", NS), xf.find("a:ext", NS)
    ox, oy, cx, cy = int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy"))
    path = sp.find("xdr:spPr/a:custGeom/a:pathLst/a:path", NS)
    if path is None:
        return None
    pw, ph = int(path.get("w", 0)) or cx, int(path.get("h", 0)) or cy

    def pt(e):
        x, y = e.get("x"), e.get("y")
        if not (re.fullmatch(r"-?\d+", x) and re.fullmatch(r"-?\d+", y)):
            raise ValueError
        return tf(ox + int(x) * cx / pw, oy + int(y) * cy / ph)

    d = []
    try:
        for el in path:
            t = el.tag.split("}")[1]
            pts = [pt(p) for p in el.findall("a:pt", NS)]
            if t == "moveTo":
                d.append("M%d %d" % pts[0])
            elif t == "lnTo":
                d.append("L%d %d" % pts[0])
            elif t == "cubicBezTo":
                d.append("C" + " ".join("%d %d" % p for p in pts))
            elif t == "quadBezTo":
                d.append("Q" + " ".join("%d %d" % p for p in pts))
            elif t == "close":
                d.append("Z")
    except ValueError:
        return None
    col, w = stroke_of(sp)
    nofill = sp.find("xdr:spPr/a:noFill", NS) is not None or sp.find("xdr:spPr/a:solidFill", NS) is None
    return {"d": "".join(d), "c": col, "w": w, "f": "none" if nofill else col}


def group_paths(grp, tf):
    """Semua coretan di dalam grup, dipetakan ke ruang 'child' grup tersebut lewat tf."""
    out = []
    for ch in grp:
        t = ch.tag.split("}")[-1]
        if t == "sp":
            p = sp_path(ch, tf)
            if p:
                out.append(p)
        elif t == "grpSp":
            xf = ch.find("xdr:grpSpPr/a:xfrm", NS)
            off, ext = xf.find("a:off", NS), xf.find("a:ext", NS)
            co, ce = xf.find("a:chOff", NS), xf.find("a:chExt", NS)
            sx = int(ext.get("cx")) / max(1, int(ce.get("cx")))
            sy = int(ext.get("cy")) / max(1, int(ce.get("cy")))
            ox, oy, cox, coy = int(off.get("x")), int(off.get("y")), int(co.get("x")), int(co.get("y"))
            out += group_paths(ch, lambda x, y, ox=ox, oy=oy, cox=cox, coy=coy, sx=sx, sy=sy, tf=tf:
                               tf(ox + (x - cox) * sx, oy + (y - coy) * sy))
    return out


def drawing_items(zf, sheet_name, geo, area):
    dp, _ = sheet_drawing(zf, sheet_name)
    if not dp:
        return [], []
    c1, r1, c2, r2 = area
    X0, Y0 = geo.x(c1 - 1), geo.y(r1 - 1)
    rels = {}
    rp = posixpath.join(posixpath.dirname(dp), "_rels", posixpath.basename(dp) + ".rels")
    if rp in zf.namelist():
        for r in ET.fromstring(zf.read(rp)):
            rels[r.get("Id")] = posixpath.normpath(posixpath.join(posixpath.dirname(dp), r.get("Target")))
    root = ET.fromstring(zf.read(dp))
    pics, svgs = [], []
    for an in root:
        if not an.tag.endswith("Anchor"):
            continue
        fr, to = an.find("xdr:from", NS), an.find("xdr:to", NS)
        if fr is None or to is None:
            continue
        g = lambda e, k: int(e.find("xdr:" + k, NS).text)
        x = geo.x(g(fr, "col")) + g(fr, "colOff") / EMU - X0
        y = geo.y(g(fr, "row")) + g(fr, "rowOff") / EMU - Y0
        x2 = geo.x(g(to, "col")) + g(to, "colOff") / EMU - X0
        y2 = geo.y(g(to, "row")) + g(to, "rowOff") / EMU - Y0
        box = {"x": round(x, 1), "y": round(y, 1), "w": round(x2 - x, 1), "h": round(y2 - y, 1)}
        pic = an.find("xdr:pic", NS)
        grp = an.find("xdr:grpSp", NS)
        sp = an.find("xdr:sp", NS)
        if pic is not None:
            emb = pic.find("xdr:blipFill/a:blip", NS).get("{%s}embed" % NS["r"])
            path = rels.get(emb)
            if path and path in zf.namelist():
                mime = mimetypes.guess_type(path)[0] or "image/png"
                pics.append({**box, "src": f"data:{mime};base64," + b64e(zf.read(path))})
        elif grp is not None:
            xf = grp.find("xdr:grpSpPr/a:xfrm", NS)
            ce, co = xf.find("a:chExt", NS), xf.find("a:chOff", NS)
            paths = group_paths(grp, lambda a, b: (a, b))
            # ruang "child" grup tingkat atas: petakan ke kotak jangkar
            vb = [int(co.get("x")), int(co.get("y")), int(ce.get("cx")), int(ce.get("cy"))]
            if paths:
                svgs.append({**box, "vb": vb, "p": paths})
        elif sp is not None:
            xf = sp.find("xdr:spPr/a:xfrm", NS)
            ext = xf.find("a:ext", NS)
            p = sp_path(sp, lambda a, b: (a, b))
            if p:
                svgs.append({**box, "vb": [0, 0, int(ext.get("cx")), int(ext.get("cy"))], "p": [p]})
    return pics, svgs


# ---------------------------------------------------------------- ekstrak satu sheet
def extract(ws, ws_f, zf, area_str, judul):
    c1, r1, c2, r2 = range_boundaries(area_str)
    geo = Geo(ws)
    merged = {}
    covered = set()
    for m in ws.merged_cells.ranges:
        if m.min_row < r1 or m.max_row > r2 or m.min_col < c1 or m.max_col > c2:
            if m.min_row > r2 or m.min_col > c2 or m.max_row < r1 or m.max_col < c1:
                continue
        a = (m.min_row, m.min_col)
        merged[a] = m
        for rr in range(m.min_row, m.max_row + 1):
            for cc in range(m.min_col, m.max_col + 1):
                if (rr, cc) != a:
                    covered.add((rr, cc))

    styles, sidx = [], {}

    def sid(css):
        if css not in sidx:
            sidx[css] = len(styles)
            styles.append(css)
        return sidx[css]

    cols = [geo.col(c) for c in range(c1, c2 + 1)]
    rows, total_h, missing = [], 0, 0
    for r in range(r1, r2 + 1):
        auto = 0
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            if cell.value not in (None, ""):
                auto = max(auto, (cell.font.sz or 11) * 1.32 * 96 / 72)
        h = geo.row(r, auto if (ws.row_dimensions.get(r) is None or not ws.row_dimensions[r].height) and auto > 18 else 0)
        if h == 0:
            continue
        cells, c = [], c1
        extended = set()
        while c <= c2:
            if (r, c) in covered or (r, c) in extended:
                c += 1
                continue
            cell = ws.cell(r, c)
            nf = cell.number_format or "General"
            txt, is_num = display(cell.value, nf)
            if ws_f is not None and cell.value is None:
                fv = ws_f.cell(r, c).value
                if isinstance(fv, str) and fv.startswith("="):
                    missing += 1
            cs = rs = 1
            mb = None
            if (r, c) in merged:
                m = merged[(r, c)]
                cs = min(m.max_col, c2) - c + 1
                rs = min(m.max_row, r2) - r + 1
                tl, tr_, bl = cell, ws.cell(m.min_row, min(m.max_col, c2)), ws.cell(min(m.max_row, r2), m.min_col)
                mb = {"top": tl.border.top, "left": tl.border.left, "right": tr_.border.right, "bottom": bl.border.bottom}
            elif isinstance(cell.value, str) and not cell.alignment.wrap_text and cell.alignment.horizontal in (None, "general", "left"):
                f = cell.font
                need = text_px(txt, f.name, f.sz or 11, bool(f.b)) + 6 + (cell.alignment.indent or 0) * 9
                avail = geo.col(c)
                j = c + 1
                while need > avail and j <= c2:
                    nx = ws.cell(r, j)
                    if nx.value not in (None, "") or (r, j) in covered or (r, j) in merged:
                        break
                    if nx.fill.fill_type == "solid" or nx.border.top.style or nx.border.bottom.style or nx.border.left.style or nx.border.right.style:
                        break
                    avail += geo.col(j)
                    extended.add((r, j))
                    j += 1
                cs = j - c
            scale = 1.0
            if txt and (r, c) not in merged and not cell.alignment.wrap_text:
                f = cell.font
                avail = sum(geo.col(i) for i in range(c, c + cs))
                need = (text_px(txt.replace("\u2005", ""), f.name, f.sz or 11, bool(f.b))
                        + 2.4 * (f.sz or 11) / 7 * txt.count("\u2005") + 5 + (cell.alignment.indent or 0) * 9)
                if need > avail - 1:
                    scale = max(0.72, (avail - 3) / need)
            cells.append([cs, rs, txt, sid(style_css(cell, is_num, mb, scale))])
            c += cs
        rows.append({"h": h, "c": cells})
        total_h += h

    pics, svgs = drawing_items(zf, ws.title, geo, (c1, r1, c2, r2))
    ps = ws.page_setup
    return {
        "judul": judul,
        "orient": ps.orientation or "landscape",
        "w": sum(cols), "h": total_h, "cols": cols, "styles": styles, "rows": rows,
        "pics": pics, "svgs": svgs,
    }, missing


# ---------------------------------------------------------------- enkripsi
def key(secret, salt):
    return hashlib.pbkdf2_hmac("sha256", secret.encode(), salt, ITER, 32)


def main():
    ap = argparse.ArgumentParser(description="Buat laporan.js dari file Excel")
    ap.add_argument("excel", help="file Excel (.xlsm/.xlsx), mis. 2026.xlsm")
    ap.add_argument("--data", default="data.js", help="data.js yang sudah punya akun admin")
    ap.add_argument("--out", default="laporan.js")
    ap.add_argument("--admin-pass", help="kata sandi admin (kalau kosong, akan ditanya)")
    a = ap.parse_args()

    pw = a.admin_pass or getpass.getpass("Kata sandi admin: ")
    src = open(a.data, encoding="utf-8").read()
    m = re.search(r"^const ADM=(\{.*\});$", src, re.M)
    if not m:
        sys.exit("Akun admin belum ada di data.js. Jalankan 'Tambah akun admin' dulu.")
    adm = json.loads(m.group(1))
    k = key(pw + ":ADMIN", b64d(adm["s"]))
    try:
        AESGCM(k).decrypt(b64d(adm["i"]), b64d(adm["c"]), None)
    except Exception:
        sys.exit("Kata sandi admin tidak cocok.")

    print("Membaca", a.excel, "(bisa beberapa detik)...")
    wb = openpyxl.load_workbook(a.excel, data_only=True)
    wbf = openpyxl.load_workbook(a.excel, read_only=False, data_only=False)
    zf = zipfile.ZipFile(a.excel)
    sheets, warn = [], 0
    for name, area, judul in LAPORAN:
        if name not in wb.sheetnames:
            sys.exit(f"Sheet '{name}' tidak ada di file Excel.")
        s, miss = extract(wb[name], wbf[name], zf, area, judul)
        warn += miss
        sheets.append(s)
        print(f"  {judul}: {len(s['rows'])} baris, {len(s['pics'])} gambar, {len(s['svgs'])} tanda tangan coretan")
    if warn:
        print(f"PERINGATAN: {warn} sel berumus belum punya angka tersimpan. Buka file di Excel, tunggu selesai menghitung, simpan (Ctrl+S), lalu jalankan ulang.")

    payload = {
        "v": 1,
        "sumber": os.path.basename(a.excel),
        "dibuat": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "sheets": sheets,
    }
    raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    iv = os.urandom(12)
    ct = AESGCM(k).encrypt(iv, raw, None)
    open(a.out, "w", encoding="utf-8").write("var LAP=" + json.dumps({"v": 1, "i": b64e(iv), "c": b64e(ct)}) + ";\n")
    print(f"Selesai: {a.out} ({len(ct) // 1024} KB). Upload ke GitHub bersama index.html.")


if __name__ == "__main__":
    main()
