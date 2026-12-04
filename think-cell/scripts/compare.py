import glob, os, sys
from PIL import Image, ImageDraw
# Pairs each gallery render with think-cell's export of the same number: ours left, think-cell right.
ours, ref, out = sys.argv[1:4]
only = sys.argv[4] if len(sys.argv) > 4 else ""
crop = lambda im: im.crop((int(im.width * 170 / 960), int(im.height * 70 / 540), int(im.width * 640 / 960), int(im.height * 430 / 540)))
rows = []
for f in sorted(glob.glob(f"{ours}/*.png")):
    name = os.path.basename(f)
    if only and only not in name: continue
    num = name.split(" ")[0][:2]
    m = glob.glob(f"{ref}/{num} *.png")
    a = crop(Image.open(f).convert("RGB"))
    b = crop(Image.open(m[0]).convert("RGB")) if m else Image.new("RGB", a.size, "white")
    rows.append((name, a, b))
w, h = rows[0][1].size
sheet = Image.new("RGB", (w * 2, len(rows) * (h + 16)), "white")
d = ImageDraw.Draw(sheet)
for i, (n, a, b) in enumerate(rows):
    y = i * (h + 16)
    d.text((4, y), "ours: " + n, fill="red")
    d.text((w + 4, y), "think-cell", fill="red")
    sheet.paste(a, (0, y + 16)); sheet.paste(b, (w, y + 16))
    d.line([(w, y), (w, y + h + 16)], fill="#999")
sheet.save(out)
