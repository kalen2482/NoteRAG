# -*- coding: utf-8 -*-
from PIL import Image
import os
OUT = r"D:/NoteRAG/assets/out"
items = [
    ("noterag-256.png", 128, "logo 128"),
    ("noterag-64.png", 64, "logo 64"),
    ("noterag.ico", 48, "ico 48"),
    ("noterag.ico", 32, "ico 32"),
    ("noterag.ico", 24, "ico 24"),
    ("noterag.ico", 16, "ico 16"),
    ("ribbon-open-32.png", 32, "面板 32"),
    ("ribbon-index-32.png", 32, "索引 32"),
    ("ribbon-settings-32.png", 32, "设置 32"),
    ("ribbon-index-64.png", 64, "索引 64"),
    ("ribbon-settings-64.png", 64, "设置 64"),
    ("titlebar-28.png", 28, "mark 28"),
    ("wizard-small-55.png", 55, "向导 55"),
]
CELLW, CELLH, PAD = 150, 120, 10
cols = 5
rows = (len(items) + cols - 1) // cols
sheet = Image.new("RGBA", (CELLW*cols, CELLH*rows), (255,255,255,255))
px = sheet.load()
for y in range(sheet.height):
    for x in range(sheet.width):
        if ((x//8)+(y//8)) % 2 == 0:
            px[x,y] = (226,226,234,255)
for i,(name, size, label) in enumerate(items):
    im = Image.open(os.path.join(OUT, name))
    if name.endswith(".ico"):
        im = im.ico.getimage((size,size)) if hasattr(im, "ico") else im
    im = im.convert("RGBA").resize((size,size), Image.LANCZOS)
    cx = (i%cols)*CELLW + CELLW//2
    cy = (i//cols)*CELLH + CELLH//2
    sheet.paste(im, (cx-size//2, cy-size//2), im)
sheet.convert("RGB").save(os.path.join(OUT, "_qa-sheet.png"))
print("ok", sheet.size)
