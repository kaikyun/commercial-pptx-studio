#!/usr/bin/env python3
"""
Generic V23 (One-Click Theme Color Swap) & V24 (One-Click Theme Font Swap) Test Utility.

Mode 1: prepare <src_pptx> <out_pptx>
  Mutates ONLY ppt/theme/theme1.xml to a high-contrast synthetic test palette & swapped fonts.
Mode 2: verify <src_pptx> <swap_preview_dir> [--slides 1,4,5,8,15]
  Reads original theme colors from src_pptx and verifies near-0% residual old colors in swapped PNGs.
"""

import argparse
import math
import os
import sys
import zipfile
from lxml import etree
from PIL import Image

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
A = f"{{{A_NS}}}"

SWAP_COLORS = {
    "lt1": "E9D5FF",      # vivid pale lilac (distance >30 from white/cream/ivory/sky/sakura lt1)
    "dk1": "231942",      # deep indigo (distinct from black/charcoal dark backgrounds)
    "dk2": "3B0764",      # deep royal purple
    "lt2": "DDD6FE",
    "accent1": "3B0764",
    "accent2": "CA8A04",  # distinct golden ochre
    "accent3": "581C87",
    "accent4": "C084FC",
    "accent5": "0F766E",
    "accent6": "BE123C",
    "hlink": "3B0764",
    "folHlink": "581C87",
}


def hex_to_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def rgb_dist(c1, c2):
    return math.sqrt(sum((a - b) ** 2 for a, b in zip(c1, c2)))


def read_theme_colors(pptx_path):
    colors = {}
    with zipfile.ZipFile(pptx_path, "r") as z:
        root = etree.fromstring(z.read("ppt/theme/theme1.xml"))
        clr = root.find(f".//{A}clrScheme")
        for child in clr:
            slot = etree.QName(child).localname
            srgb = child.find(f"{A}srgbClr")
            if srgb is not None:
                colors[slot] = srgb.get("val").upper()
    return colors


def prepare(src_pptx, out_pptx):
    os.makedirs(os.path.dirname(os.path.abspath(out_pptx)), exist_ok=True)
    with zipfile.ZipFile(src_pptx, "r") as zin, zipfile.ZipFile(out_pptx, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.is_dir():
                continue
            data = zin.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                root = etree.fromstring(data)
                clr_scheme = root.find(f".//{A}clrScheme")
                for slot, hx in SWAP_COLORS.items():
                    node = clr_scheme.find(f"{A}{slot}")
                    if node is not None:
                        node.clear()
                        etree.SubElement(node, f"{A}srgbClr", val=hx)
                # Swap major <-> minor fonts cleanly (latin, ea, Hans, Hant)
                maj_el = root.find(f".//{A}fontScheme/{A}majorFont/{A}latin")
                min_el = root.find(f".//{A}fontScheme/{A}minorFont/{A}latin")
                orig_maj = maj_el.get("typeface") if maj_el is not None else "Source Han Serif CN"
                orig_min = min_el.get("typeface") if min_el is not None else "Source Han Sans CN"
                new_maj = orig_min if orig_min != orig_maj else "Source Han Serif CN"
                new_min = orig_maj if orig_min != orig_maj else "Source Han Sans CN"
                for tag, fname in [("majorFont", new_maj), ("minorFont", new_min)]:
                    fnode = root.find(f".//{A}fontScheme/{A}{tag}")
                    for sub, val in [("latin", fname), ("ea", fname), ("cs", "")]:
                        el = fnode.find(f"{A}{sub}")
                        if el is not None:
                            el.set("typeface", val)
                    for fscript in fnode.findall(f"{A}font"):
                        if fscript.get("script") in ("Hans", "Hant"):
                            fscript.set("typeface", fname)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item.filename, data)
    print(f"Prepared V23/V24 swap test deck: {out_pptx}")


def verify_rendered(src_pptx, swap_dir, slide_nums):
    orig = read_theme_colors(src_pptx)
    old_dk2 = hex_to_rgb(orig.get("dk2", "17243E"))
    old_lt1 = hex_to_rgb(orig.get("lt1", "F6F3EC"))
    old_a2 = hex_to_rgb(orig.get("accent2", "E4572E"))
    new_dk2 = hex_to_rgb(SWAP_COLORS["dk2"])
    new_lt1 = hex_to_rgb(SWAP_COLORS["lt1"])
    new_a2 = hex_to_rgb(SWAP_COLORS["accent2"])

    all_ok = True
    for p in slide_nums:
        candidates = [
            os.path.join(swap_dir, f"slide-{p:02d}.png"),
            os.path.join(swap_dir, f"slide-{p}.png"),
        ]
        sp = next((c for c in candidates if os.path.exists(c)), None)
        if not sp:
            print(f"  [SKIP] Slide {p} PNG not found in {swap_dir}")
            continue
        im = Image.open(sp).convert("RGB").resize((640, 360), Image.Resampling.NEAREST)
        n = im.width * im.height
        color_counts = im.getcolors(maxcolors=n)
        if color_counts is None:
            pix = list(im.get_flattened_data() if hasattr(im, "get_flattened_data") else im.getdata())
            from collections import Counter
            color_counts = [(cnt, px) for px, cnt in Counter(pix).items()]
        c_old_dk2 = sum(cnt for cnt, px in color_counts if rgb_dist(px, old_dk2) < 15) / n * 100
        c_old_lt1 = sum(cnt for cnt, px in color_counts if rgb_dist(px, old_lt1) < 8) / n * 100
        c_old_a2 = sum(cnt for cnt, px in color_counts if rgb_dist(px, old_a2) < 22) / n * 100
        c_new_dk2 = sum(cnt for cnt, px in color_counts if rgb_dist(px, new_dk2) < 18) / n * 100
        c_new_lt1 = sum(cnt for cnt, px in color_counts if rgb_dist(px, new_lt1) < 10) / n * 100
        c_new_a2 = sum(cnt for cnt, px in color_counts if rgb_dist(px, new_a2) < 25) / n * 100
        print(
            f"  P{p:02d} swap: old(dk2={c_old_dk2:.2f}%, lt1={c_old_lt1:.2f}%, a2={c_old_a2:.2f}%) | "
            f"new(dk2={c_new_dk2:.2f}%, lt1={c_new_lt1:.2f}%, a2={c_new_a2:.2f}%)"
        )
        if c_old_dk2 > 0.25 or c_old_lt1 > 0.25 or c_old_a2 > 0.10:
            all_ok = False
    print("V23 Render Swap Result:", "PASS" if all_ok else "FAIL")
    sys.exit(0 if all_ok else 1)


def main():
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="mode", required=True)
    p1 = sub.add_parser("prepare")
    p1.add_argument("src_pptx")
    p1.add_argument("out_pptx")
    p2 = sub.add_parser("verify")
    p2.add_argument("src_pptx")
    p2.add_argument("swap_dir")
    p2.add_argument("--slides", default="1,4,5,8,15")
    args = parser.parse_args()
    if args.mode == "prepare":
        prepare(args.src_pptx, args.out_pptx)
    else:
        nums = [int(x.strip()) for x in args.slides.split(",") if x.strip()]
        verify_rendered(args.src_pptx, args.swap_dir, nums)


if __name__ == "__main__":
    main()
