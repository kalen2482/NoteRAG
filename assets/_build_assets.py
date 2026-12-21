#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
NoteRAG v1.0 图标资源构建（含全新 4 组 16 枚高清 OneNote 功能区图标）。

管线：SVG --(Edge 无头渲染, 4x 超采样)--> PNG --(Pillow LANCZOS)--> 各尺寸 PNG + 多尺寸 ICO
"""
import os
import subprocess
import sys
import time
from PIL import Image

ROOT = r"D:\NoteRAG"
SRC = os.path.join(ROOT, "assets", "src")
OUT = os.path.join(ROOT, "assets", "out")
TMP = os.path.join(ROOT, "tmp_qa8", "render")
EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"

os.makedirs(SRC, exist_ok=True)
os.makedirs(OUT, exist_ok=True)
os.makedirs(TMP, exist_ok=True)

# 现代圆角微标 + 清晰矢量图形（32px/64px 下笔画饱满、高对比、一眼可辨）
RIBBON_SVGS = {
    "rib-ai-summary": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#F3E8FF" stroke="#C084FC" stroke-width="2.5"/>
      <path d="M18 22h20M18 32h26M18 42h16" stroke="#6D28D9" stroke-width="4.5" stroke-linecap="round"/>
      <path d="M46 13l2.2 5.3L53.5 20.5l-5.3 2.2L46 28l-2.2-5.3-5.3-2.2 5.3-2.2z" fill="#7C3AED"/>
    </svg>""",
    "rib-ai-todo": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#F3E8FF" stroke="#C084FC" stroke-width="2.5"/>
      <rect x="15" y="17" width="13" height="13" rx="3.5" fill="#7C3AED"/>
      <path d="M18.5 23.5l2.5 2.5 4.5-5" fill="none" stroke="#FFF" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/>
      <path d="M34 23.5h15" stroke="#5B21B6" stroke-width="4.2" stroke-linecap="round"/>
      <rect x="15" y="35" width="13" height="13" rx="3.5" fill="none" stroke="#7C3AED" stroke-width="3"/>
      <path d="M34 41.5h15" stroke="#5B21B6" stroke-width="4.2" stroke-linecap="round"/>
    </svg>""",
    "rib-ai-polish": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#F3E8FF" stroke="#C084FC" stroke-width="2.5"/>
      <path d="M18 46L41 23" stroke="#6D28D9" stroke-width="5" stroke-linecap="round"/>
      <path d="M36 28l5-5" stroke="#DDD6FE" stroke-width="3" stroke-linecap="round"/>
      <path d="M45 14l1.8 4.2 4.2 1.8-4.2 1.8L45 26l-1.8-4.2-4.2-1.8 4.2-1.8z" fill="#7C3AED"/>
      <circle cx="24" cy="21" r="2.5" fill="#8B5CF6"/>
      <circle cx="45" cy="39" r="2.5" fill="#8B5CF6"/>
    </svg>""",
    "rib-md-live": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#8B5CF6"/><stop offset="100%" stop-color="#5B21B6"/></linearGradient></defs>
      <rect x="4" y="4" width="56" height="56" rx="15" fill="url(#g)"/>
      <path d="M14 42V22h4.5l6.5 9 6.5-9H36v20h-4.5V29.5L25 38l-6.5-8.5V42z" fill="#FFF"/>
      <path d="M46 22v14m0 0l-5-5m5 5l5-5" fill="none" stroke="#FDE047" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>""",
    "rib-md-paste": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="2.5"/>
      <rect x="17" y="16" width="30" height="35" rx="5" fill="#FFF" stroke="#6D28D9" stroke-width="3.2"/>
      <rect x="24" y="11" width="16" height="8" rx="3" fill="#7C3AED"/>
      <path d="M23 39V28l4.5 5.5L32 28v11M39 28v10m0 0l-3.5-3.5M39 38l3.5-3.5" fill="none" stroke="#6D28D9" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>""",
    "rib-md-convert": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#FEFCE8" stroke="#FDE047" stroke-width="2.5"/>
      <path d="M35 12L19 34h12l-3 18 17-23H33z" fill="#7C3AED" stroke="#5B21B6" stroke-width="1.5" stroke-linejoin="round"/>
    </svg>""",
    "rib-md-copy": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="2.5"/>
      <rect x="15" y="19" width="24" height="28" rx="4" fill="#FFF" stroke="#64748B" stroke-width="3"/>
      <path d="M27 33h21m0 0l-6-6m6 6l-6 6" fill="none" stroke="#7C3AED" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>""",
    "rib-blk-code": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#F1F5F9" stroke="#CBD5E1" stroke-width="2.5"/>
      <path d="M24 22L14 32l10 10M40 22l10 10-10 10" fill="none" stroke="#6D28D9" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round"/>
      <path d="M35 19l-6 26" fill="none" stroke="#0EA5E9" stroke-width="3.8" stroke-linecap="round"/>
    </svg>""",
    "rib-blk-info": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#E0F2FE" stroke="#7DD3FC" stroke-width="2.5"/>
      <circle cx="32" cy="32" r="17" fill="#0284C7"/>
      <path d="M32 29v11" stroke="#FFF" stroke-width="4.2" stroke-linecap="round"/>
      <circle cx="32" cy="22" r="2.6" fill="#FFF"/>
    </svg>""",
    "rib-blk-warn": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#FEF3C7" stroke="#FCD34D" stroke-width="2.5"/>
      <path d="M32 14L51 47H13z" fill="#D97706" stroke="#B45309" stroke-width="2" stroke-linejoin="round"/>
      <path d="M32 26v10" stroke="#FFF" stroke-width="4" stroke-linecap="round"/>
      <circle cx="32" cy="42" r="2.4" fill="#FFF"/>
    </svg>""",
    "rib-blk-table": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="2.5"/>
      <rect x="14" y="16" width="36" height="32" rx="4" fill="#FFF" stroke="#6D28D9" stroke-width="3"/>
      <rect x="14" y="16" width="36" height="10" rx="3" fill="#7C3AED"/>
      <path d="M14 37h36M26 26v22M38 26v22" stroke="#94A3B8" stroke-width="2.5"/>
    </svg>""",
    "rib-blk-toc": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="2.5"/>
      <circle cx="18" cy="20" r="3.2" fill="#7C3AED"/>
      <path d="M26 20h22" stroke="#475569" stroke-width="4" stroke-linecap="round"/>
      <circle cx="24" cy="32" r="2.8" fill="#0EA5E9"/>
      <path d="M32 32h16" stroke="#64748B" stroke-width="3.6" stroke-linecap="round"/>
      <circle cx="24" cy="44" r="2.8" fill="#0EA5E9"/>
      <path d="M32 44h16" stroke="#64748B" stroke-width="3.6" stroke-linecap="round"/>
    </svg>""",
    "rib-sys-merge": """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
      <rect x="4" y="4" width="56" height="56" rx="15" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="2.5"/>
      <path d="M16 20h18M16 32h14M16 44h22" stroke="#475569" stroke-width="4" stroke-linecap="round"/>
      <path d="M40 20h6a4 4 0 0 1 4 4v12a4 4 0 0 1-4 4h-6m0 0l5-5m-5 5l5 5" fill="none" stroke="#7C3AED" stroke-width="3.8" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>""",
}


def render(svg_path, out_png, size):
    if os.path.exists(out_png):
        os.remove(out_png)

    html_path = out_png + ".html"
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(
            "<!doctype html><html><head><meta charset=\"utf-8\"><style>"
            "html,body{margin:0;padding:0;background:transparent;overflow:hidden;}"
            "img{display:block;width:100vw;height:100vh;object-fit:contain;}"
            "</style></head><body><img src=\""
            + "file:///" + svg_path.replace("\\", "/")
            + "\"></body></html>"
        )

    args = [
        EDGE,
        "--headless=new",
        "--disable-gpu",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-extensions",
        "--disable-sync",
        "--disable-lcd-text",
        "--force-device-scale-factor=1",
        "--user-data-dir=" + os.path.join(ROOT, "tmp_qa8", "edge"),
        "--window-size=%d,%d" % (size, size),
        "--default-background-color=00000000",
        "--hide-scrollbars",
        "--virtual-time-budget=3000",
        "--screenshot=" + out_png,
        "file:///" + html_path.replace("\\", "/"),
    ]
    subprocess.run(args, check=False, capture_output=True, timeout=120)
    for _ in range(60):
        if os.path.exists(out_png):
            break
        time.sleep(0.05)
    if not os.path.exists(out_png):
        raise RuntimeError("渲染失败: %s" % svg_path)
    im = Image.open(out_png)
    im.load()
    im = im.convert("RGBA")
    bbox = im.getbbox()
    if bbox is None:
        raise RuntimeError("渲染结果全透明: %s" % svg_path)
    cover = max(bbox[2] - bbox[0], bbox[3] - bbox[1]) / float(size)
    if cover < 0.55:
        raise RuntimeError("渲染内容占比过低 (%.0f%%): %s" % (cover * 100, svg_path))
    return im


def square(im, size):
    return im.resize((size, size), Image.LANCZOS)


def put(img, name, size):
    p = os.path.join(OUT, name)
    square(img, size).save(p, format="PNG", optimize=True)
    print("写出 %s (%d B)" % (name, os.path.getsize(p)))


def main():
    logo_svg = os.path.join(SRC, "noterag-logo.svg")
    mark_svg = os.path.join(SRC, "noterag-mark.svg")
    g_index_svg = os.path.join(SRC, "glyph-index.svg")
    g_set_svg = os.path.join(SRC, "glyph-settings.svg")

    logo = render(logo_svg, os.path.join(TMP, "logo-1024.png"), 1024)
    mark = render(mark_svg, os.path.join(TMP, "mark-1024.png"), 1024)
    g_index = render(g_index_svg, os.path.join(TMP, "glyph-index-512.png"), 512)
    g_set = render(g_set_svg, os.path.join(TMP, "glyph-settings-512.png"), 512)

    sizes = [(16, 16), (20, 20), (24, 24), (32, 32), (40, 40), (48, 48), (64, 64), (128, 128), (256, 256)]
    ico = os.path.join(OUT, "noterag.ico")
    logo.save(ico, format="ICO", sizes=sizes)

    put(logo, "noterag-256.png", 256)
    put(logo, "noterag-64.png", 64)
    put(logo, "ribbon-open-32.png", 32)
    put(logo, "ribbon-open-64.png", 64)
    put(g_index, "ribbon-index-32.png", 32)
    put(g_index, "ribbon-index-64.png", 64)
    put(g_set, "ribbon-settings-32.png", 32)
    put(g_set, "ribbon-settings-64.png", 64)
    put(mark, "titlebar-22.png", 22)
    put(mark, "titlebar-28.png", 28)
    put(logo, "titlebar-tile-22.png", 22)
    put(logo, "titlebar-tile-28.png", 28)
    put(logo, "wizard-small-55.png", 55)

    for key, svg_body in sorted(RIBBON_SVGS.items()):
        svg_file = os.path.join(SRC, key + ".svg")
        with open(svg_file, "w", encoding="utf-8") as f:
            f.write(svg_body.strip() + "\n")
        hi = render(svg_file, os.path.join(TMP, key + "-256.png"), 256)
        put(hi, key + "-32.png", 32)
        put(hi, key + "-64.png", 64)

    print("全部图标构建完成。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
