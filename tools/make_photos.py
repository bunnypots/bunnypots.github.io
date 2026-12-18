"""Shrinks every photo in photos/ into photos/small/ and writes photos/index.json.
Runs automatically on GitHub whenever photos are uploaded."""
import json, os, re, unicodedata
from PIL import Image, ImageOps

SRC, OUT = "photos", os.path.join("photos", "small")
EXTS = (".jpg", ".jpeg", ".png", ".webp")
os.makedirs(OUT, exist_ok=True)

def key(name):
    s = unicodedata.normalize("NFD", name.lower())
    s = "".join(c for c in s if not unicodedata.combining(c)).replace("&", "and")
    return re.sub(r"[^a-z0-9]", "", s)

photos, keep = {}, set()
for f in sorted(os.listdir(SRC)):
    base, ext = os.path.splitext(f)
    if ext.lower() not in EXTS or not os.path.isfile(os.path.join(SRC, f)):
        continue
    out = base + ".jpg"
    keep.add(out)
    src, dst = os.path.join(SRC, f), os.path.join(OUT, out)
    if not os.path.exists(dst) or os.path.getmtime(dst) < os.path.getmtime(src):
        try:
            im = ImageOps.exif_transpose(Image.open(src))
            if im.mode in ("RGBA", "LA", "P"):
                im = im.convert("RGBA")
                bg = Image.new("RGB", im.size, "white"); bg.paste(im, mask=im.split()[-1]); im = bg
            im = im.convert("RGB"); im.thumbnail((480, 480))
            im.save(dst, "JPEG", quality=80, optimize=True, progressive=True)
        except Exception as e:
            print("Skipped", f, "-", e); keep.discard(out); continue
    photos[key(base)] = out

for f in os.listdir(OUT):
    if f not in keep:
        os.remove(os.path.join(OUT, f))
json.dump({"photos": photos}, open(os.path.join(SRC, "index.json"), "w"), indent=1, ensure_ascii=False)
print(len(photos), "photos ready")
