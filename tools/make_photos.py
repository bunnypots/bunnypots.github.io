"""Turns every photo in photos/ into a uniform shop tile in photos/small/
(gold frame + Bunnypot's logo badge) and writes photos/index.json.
Runs automatically on GitHub whenever photos are uploaded."""
import json, os, re, unicodedata
from PIL import Image, ImageOps, ImageDraw, ImageFilter

SRC, OUT = "photos", os.path.join("photos", "small")
EXTS = (".jpg", ".jpeg", ".png", ".webp")
S, FINAL = 800, 480                     # design size, saved size
GOLD = (227, 155, 45)
VERSION = "frame-v1"                    # change to rebuild every tile
os.makedirs(OUT, exist_ok=True)

# Bulk import: any .zip placed in photos/import is unpacked into photos/ and removed
import zipfile
IMP = os.path.join(SRC, "import")
if os.path.isdir(IMP):
    for z in sorted(os.listdir(IMP)):
        zp = os.path.join(IMP, z)
        if z.lower().endswith(".zip"):
            with zipfile.ZipFile(zp) as zf:
                for m in zf.infolist():
                    name = os.path.basename(m.filename)
                    if name and os.path.splitext(name)[1].lower() in EXTS:
                        open(os.path.join(SRC, name), "wb").write(zf.read(m))
            os.remove(zp)
    if not os.listdir(IMP):
        os.rmdir(IMP)
# QuickBooks photo queue: photos/import/*.json = [{"name": product name, "url": temporary link, "ext": ".jpg"}]
# written by the order sheet's daily photo sync. Each photo is downloaded and saved as photos/<product name><ext>,
# replacing any older photo of the same product.
import json as _json, urllib.request
if os.path.isdir(IMP):
    for q in sorted(os.listdir(IMP)):
        qp = os.path.join(IMP, q)
        if not q.lower().endswith(".json"):
            continue
        try:
            items = _json.load(open(qp, encoding="utf-8"))
        except Exception as e:
            print("bad queue file", q, e); os.remove(qp); continue
        for it in items:
            name = re.sub(r'[\\/:*?"<>|#%]+', " ", str(it.get("name", ""))).strip()
            ext = str(it.get("ext", ".jpg")).lower()
            if not name or ext not in EXTS:
                continue
            try:
                data = urllib.request.urlopen(urllib.request.Request(it["url"], headers={"User-Agent": "bunnypots-photo-sync"}), timeout=60).read()
            except Exception as e:
                print("download failed:", name, e); continue
            k = re.sub(r"[^a-z0-9]", "", "".join(c for c in unicodedata.normalize("NFD", name.lower()) if not unicodedata.combining(c)).replace("&", "and"))
            for f in os.listdir(SRC):
                b, x = os.path.splitext(f)
                if x.lower() in EXTS and os.path.isfile(os.path.join(SRC, f)) and f != name + ext:
                    bk = re.sub(r"[^a-z0-9]", "", "".join(c for c in unicodedata.normalize("NFD", b.lower()) if not unicodedata.combining(c)).replace("&", "and"))
                    if bk == k:
                        os.remove(os.path.join(SRC, f))
            open(os.path.join(SRC, name + ext), "wb").write(data)
            print("photo from QuickBooks:", name + ext)
        os.remove(qp)
    if os.path.isdir(IMP) and not os.listdir(IMP):
        os.rmdir(IMP)
LOGO = Image.open("logo.jpg").convert("RGB")

def key(name):
    s = unicodedata.normalize("NFD", name.lower())
    s = "".join(c for c in s if not unicodedata.combining(c)).replace("&", "and")
    return re.sub(r"[^a-z0-9]", "", s)

def load(p):
    im = ImageOps.exif_transpose(Image.open(p))
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA"); bg = Image.new("RGB", im.size, "white")
        bg.paste(im, mask=im.split()[-1]); im = bg
    return im.convert("RGB")

def trim(im):
    """Crop plain white borders. Returns (cropped, is_scene_photo)."""
    mask = ImageOps.grayscale(im).point(lambda v: 255 if v < 238 else 0).filter(ImageFilter.MedianFilter(5))
    w, h = im.size
    box = mask.getbbox() or (0, 0, w, h)
    scene = sum([box[0] <= 2, box[1] <= 2, box[2] >= w - 2, box[3] >= h - 2]) >= 3
    box = (max(0, box[0] - 4), max(0, box[1] - 4), min(w, box[2] + 4), min(h, box[3] + 4))
    return im.crop(box), scene

def rmask(size, r):
    m = Image.new("L", size, 0); ImageDraw.Draw(m).rounded_rectangle((0, 0, size[0] - 1, size[1] - 1), r, fill=255); return m

def tile(im):
    c = Image.new("RGB", (S, S), "white"); d = ImageDraw.Draw(c)
    d.rounded_rectangle((14, 14, S - 15, S - 15), 36, outline=GOLD, width=8)
    p, scene = trim(im)
    f = S * 0.74 / max(p.size)
    p = p.resize((max(1, round(p.width * f)), max(1, round(p.height * f))), Image.LANCZOS)
    c.paste(p, ((S - p.width) // 2, (S - p.height) // 2 - 10), rmask(p.size, 22) if scene else None)
    b = 120; bx = by = S - b - 40
    d.ellipse((bx - 6, by - 6, bx + b + 6, by + b + 6), fill="white", outline=GOLD, width=4)
    circ = Image.new("L", (b, b), 0); ImageDraw.Draw(circ).ellipse((0, 0, b - 1, b - 1), fill=255)
    c.paste(LOGO.resize((b, b), Image.LANCZOS), (bx, by), circ)
    return c.resize((FINAL, FINAL), Image.LANCZOS)

stamp_file = os.path.join(OUT, ".version")
rebuild = not os.path.exists(stamp_file) or open(stamp_file).read().strip() != VERSION
# What each tile was made from, so a photo replaced under the same name is made again
import hashlib
sums_file = os.path.join(OUT, ".sources.json")
try: old_sums = json.load(open(sums_file, encoding="utf-8"))
except Exception: old_sums = {}
photos, keep, sums = {}, {".version", ".sources.json"}, {}
for f in sorted(os.listdir(SRC)):
    base, ext = os.path.splitext(f)
    src = os.path.join(SRC, f)
    if ext.lower() not in EXTS or not os.path.isfile(src):
        continue
    out = base + ".jpg"; dst = os.path.join(OUT, out)
    keep.add(out)
    sums[f] = hashlib.sha1(open(src, "rb").read()).hexdigest()
    if rebuild or not os.path.exists(dst) or old_sums.get(f) != sums[f]:
        try:
            tile(load(src)).save(dst, "JPEG", quality=82, optimize=True, progressive=True)
        except Exception as e:
            print("Skipped", f, "-", e); keep.discard(out); sums.pop(f); continue
    photos[key(base)] = out

for f in os.listdir(OUT):
    if f not in keep:
        os.remove(os.path.join(OUT, f))
open(stamp_file, "w").write(VERSION)
json.dump(sums, open(sums_file, "w", encoding="utf-8"), indent=1, ensure_ascii=False)
json.dump({"photos": photos}, open(os.path.join(SRC, "index.json"), "w"), indent=1, ensure_ascii=False)
print(len(photos), "photos ready")
