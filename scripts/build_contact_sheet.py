#!/usr/bin/env python3
"""
Gallery-Grade Contact Sheet (Thumbnail Grid Overview) Generator for commercial-pptx-studio.

Stitches rendered 1920x1080 slide-*.png previews into a single high-resolution contact sheet PNG:
- Rapid visual QA of deck pacing, whitespace rhythm, and color consistency across all slides
- Ready-to-use marketplace product showcase image (Taobao / Xianyu / Xiaohongshu / Gumroad)

Zero external dependencies beyond Pillow (already in skill .venv).

Usage:
  python build_contact_sheet.py <preview_dir> <out_png> \
    [--cols 4] [--title "模板名称"] [--subtitle "16:9 原生可编辑"] [--theme light|dark]
"""

import argparse
import glob
import math
import os
import re
import shutil
import subprocess
import sys
from PIL import Image, ImageDraw, ImageFont


FONT_CANDIDATES_BOLD = [
    # macOS user & system CJK fonts
    os.path.expanduser("~/Library/Fonts/SourceHanSansCN-Bold.otf"),
    os.path.expanduser("~/Library/Fonts/SourceHanSansCN-Medium.otf"),
    "/Library/Fonts/SourceHanSansCN-Bold.otf",
    "/Library/Fonts/SourceHanSansCN-Medium.otf",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/System/Library/Fonts/STHeiti Medium.ttc",
    # Linux / cloud container CJK fonts
    os.path.expanduser("~/.local/share/fonts/SourceHanSansCN-Bold.otf"),
    os.path.expanduser("~/.fonts/SourceHanSansCN-Bold.otf"),
    "/usr/share/fonts/opentype/source-han-sans/SourceHanSansCN-Bold.otf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJKSC-Bold.otf",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    "/usr/share/fonts/truetype/arphic/uming.ttc",
]

FONT_CANDIDATES_REG = [
    # macOS user & system CJK fonts
    os.path.expanduser("~/Library/Fonts/SourceHanSansCN-Regular.otf"),
    os.path.expanduser("~/Library/Fonts/SourceHanSansCN-Normal.otf"),
    "/Library/Fonts/SourceHanSansCN-Regular.otf",
    "/Library/Fonts/SourceHanSansCN-Normal.otf",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/System/Library/Fonts/STHeiti Light.ttc",
    # Linux / cloud container CJK fonts
    os.path.expanduser("~/.local/share/fonts/SourceHanSansCN-Regular.otf"),
    os.path.expanduser("~/.fonts/SourceHanSansCN-Regular.otf"),
    "/usr/share/fonts/opentype/source-han-sans/SourceHanSansCN-Regular.otf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJKSC-Regular.otf",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    "/usr/share/fonts/truetype/arphic/uming.ttc",
]

_FC_FONT_CACHE = {}


def _discover_cjk_font_via_fontconfig(bold=False):
    if bold in _FC_FONT_CACHE:
        return _FC_FONT_CACHE[bold]
    fc_match = shutil.which("fc-match")
    if not fc_match:
        _FC_FONT_CACHE[bold] = None
        return None
    weight = "bold" if bold else "regular"
    patterns = [
        f"Source Han Sans CN:weight={weight}",
        f"Noto Sans CJK SC:weight={weight}",
        f"PingFang SC:weight={weight}",
        f"WenQuanYi Zen Hei:weight={weight}",
        f"Source Han Serif CN:weight={weight}",
        f":lang=zh:weight={weight}",
    ]
    for pat in patterns:
        try:
            proc = subprocess.run(
                [fc_match, "-f", "%{file}\n", pat],
                capture_output=True,
                text=True,
                timeout=3,
                check=False,
            )
            fpath = (proc.stdout or "").strip().splitlines()[0] if proc.stdout else ""
            if fpath and os.path.isfile(fpath) and fpath.lower().endswith((".otf", ".ttf", ".ttc")):
                _FC_FONT_CACHE[bold] = fpath
                return fpath
        except Exception:
            continue
    _FC_FONT_CACHE[bold] = None
    return None


def load_font(size, bold=False):
    candidates = list(FONT_CANDIDATES_BOLD if bold else FONT_CANDIDATES_REG)
    fc_path = _discover_cjk_font_via_fontconfig(bold=bold)
    if fc_path and fc_path not in candidates:
        candidates.append(fc_path)
    for path in candidates:
        if os.path.isfile(path):
            try:
                return ImageFont.truetype(path, size), True
            except Exception:
                continue
    return ImageFont.load_default(), False


def find_slides(preview_dir):
    paths = glob.glob(os.path.join(preview_dir, "slide-*.png"))
    if not paths:
        paths = glob.glob(os.path.join(preview_dir, "*.png"))
    def _sort_key(p):
        m = re.search(r"(\d+)(?!.*\d)", os.path.basename(p))
        return (int(m.group(1)) if m else 9999, os.path.basename(p))
    return sorted(paths, key=_sort_key)


def build_contact_sheet(
    preview_dir,
    out_png,
    cols=4,
    thumb_w=640,
    title="",
    subtitle="",
    theme="light",
):
    slides = find_slides(preview_dir)
    if not slides:
        raise FileNotFoundError(f"No PNG slide previews found in: {preview_dir}")

    n = len(slides)
    eff_cols = max(1, min(cols, n))
    rows = math.ceil(n / eff_cols)

    # Exact 16:9 thumbnail height
    thumb_h = round(thumb_w * 9 / 16)
    pad_outer = 56
    gap_x = 32
    gap_y = 44
    label_h = 28
    header_h = 112 if (title or subtitle) else 24

    canvas_w = pad_outer * 2 + eff_cols * thumb_w + (eff_cols - 1) * gap_x
    canvas_h = pad_outer + header_h + rows * (thumb_h + label_h) + (rows - 1) * gap_y + pad_outer

    if theme == "dark":
        bg_col = (18, 21, 27)
        title_col = (244, 246, 249)
        sub_col = (156, 163, 175)
        border_col = (55, 62, 74)
        shadow_col = (8, 10, 14)
        pill_bg = (31, 41, 55)
        pill_txt = (229, 231, 235)
        rule_col = (44, 50, 62)
    else:
        bg_col = (243, 244, 246)
        title_col = (17, 24, 39)
        sub_col = (100, 110, 122)
        border_col = (209, 213, 219)
        shadow_col = (224, 227, 232)
        pill_bg = (229, 231, 235)
        pill_txt = (55, 65, 81)
        rule_col = (218, 222, 228)

    sheet = Image.new("RGB", (canvas_w, canvas_h), bg_col)
    draw = ImageDraw.Draw(sheet)

    if title or subtitle:
        f_title, has_cjk_bold = load_font(34, bold=True)
        f_sub, has_cjk_reg = load_font(18, bold=False)
        f_badge, _ = load_font(17, bold=True)
        has_cjk = has_cjk_bold and has_cjk_reg
        if not has_cjk:
            print(
                "[WARN] No CJK TrueType/OpenType font found on host (tried SourceHanSansCN / NotoSansCJK / PingFang / fc-match); "
                "falling back to ASCII badge text to avoid tofu boxes.",
                file=sys.stderr,
            )

        tx = pad_outer
        ty = pad_outer - 6
        if title:
            draw.text((tx, ty), title, fill=title_col, font=f_title)
        if subtitle:
            draw.text((tx, ty + 48), subtitle, fill=sub_col, font=f_sub)

        badge_text = f"共 {n} 页 · 16:9 高清总览" if has_cjk else f"{n} Slides | 16:9 Overview"
        bbox = draw.textbbox((0, 0), badge_text, font=f_badge)
        tw = bbox[2] - bbox[0]
        th = bbox[3] - bbox[1]
        bw = tw + 30
        bh = th + 18
        bx = canvas_w - pad_outer - bw
        by = ty + 6
        draw.rectangle([bx, by, bx + bw, by + bh], fill=pill_bg)
        draw.text((bx + (bw - tw) // 2 - bbox[0], by + (bh - th) // 2 - bbox[1]), badge_text, fill=pill_txt, font=f_badge)

        rule_y = pad_outer + header_h - 24
        draw.line([(pad_outer, rule_y), (canvas_w - pad_outer, rule_y)], fill=rule_col, width=1)

    f_num, _ = load_font(15, bold=True)

    grid_top = pad_outer + header_h
    for idx, spath in enumerate(slides):
        r = idx // eff_cols
        c = idx % eff_cols
        x = pad_outer + c * (thumb_w + gap_x)
        y = grid_top + r * (thumb_h + label_h + gap_y)

        # Subtle flat offset shadow (no noisy blur artifacts)
        draw.rectangle([x + 4, y + 4, x + thumb_w + 4, y + thumb_h + 4], fill=shadow_col)

        im = Image.open(spath).convert("RGB")
        im_resized = im.resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
        sheet.paste(im_resized, (x, y))

        # 1px crisp frame border
        draw.rectangle([x, y, x + thumb_w, y + thumb_h], outline=border_col, width=1)

        # Clean page index label underneath
        lbl = f"P{idx + 1:02d}"
        draw.text((x + 2, y + thumb_h + 8), lbl, fill=sub_col, font=f_num)

    os.makedirs(os.path.dirname(os.path.abspath(out_png)), exist_ok=True)
    sheet.save(out_png, format="PNG", optimize=True)
    print(f"Contact sheet generated: {out_png} ({canvas_w}x{canvas_h}px, {n} slides, {eff_cols} cols)")
    return out_png


def main():
    parser = argparse.ArgumentParser(description="Build a gallery contact sheet PNG from 1920x1080 slide previews.")
    parser.add_argument("preview_dir", help="Directory containing slide-*.png files")
    parser.add_argument("out_png", help="Output path for contact_sheet.png")
    parser.add_argument("--cols", type=int, default=4, help="Columns per row (default 4)")
    parser.add_argument("--thumb-width", type=int, default=640, help="Width of each slide thumbnail in px (default 640)")
    parser.add_argument("--title", default="", help="Optional header title")
    parser.add_argument("--subtitle", default="", help="Optional header subtitle")
    parser.add_argument("--theme", choices=["light", "dark"], default="light", help="Gallery backdrop theme")
    args = parser.parse_args()

    build_contact_sheet(
        args.preview_dir,
        args.out_png,
        cols=args.cols,
        thumb_w=args.thumb_width,
        title=args.title,
        subtitle=args.subtitle,
        theme=args.theme,
    )


if __name__ == "__main__":
    main()
