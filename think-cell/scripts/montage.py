import sys
from PIL import Image, ImageDraw
out, cols, w, *files = sys.argv[1:]
cols, w = int(cols), int(w)
ims = [Image.open(f).convert("RGB") for f in files]
h = max(int(im.height * w / im.width) for im in ims)
rows = (len(ims) + cols - 1) // cols
sheet = Image.new("RGB", (cols * w, rows * (h + 14)), "white")
d = ImageDraw.Draw(sheet)
for i, (f, im) in enumerate(zip(files, ims)):
    x, y = (i % cols) * w, (i // cols) * (h + 14)
    sheet.paste(im.resize((w, int(im.height * w / im.width))), (x, y + 14))
    d.text((x + 2, y), f.split("/")[-1][:60], fill="red")
    d.rectangle([x, y + 14, x + w - 1, y + 14 + h - 1], outline="#ccc")
sheet.save(out)
