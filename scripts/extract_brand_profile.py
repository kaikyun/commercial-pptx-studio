#!/usr/bin/env python3
"""
Extract reusable Brand Profile (12 theme colors, fonts, canvas, layout inventory) from:
  - .pptx                     : OOXML theme1.xml + slide srgbClr + font audit + slideLayout inventory
  - .png / .jpg / .jpeg / .webp : Pillow median-cut perceptual palette clustering + WCAG AA 12-slot synthesis
  - .pdf                      : Poppler pdftoppm (first 3 pages) -> perceptual palette clustering + WCAG AA 12-slot synthesis

Supports the 4-layer separation (Brand / Style / Layout / Deck):
Outputs a JSON profile whose `theme` block plugs directly into polish_ooxml.py --theme / generate_theme_skins.py.

Usage:
  python extract_brand_profile.py <input.pptx|image|pdf> [--out-json brand_profile.json] [--out-md brand_profile.md]
"""

import argparse
import colorsys
import glob
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from collections import Counter
from lxml import etree
from PIL import Image

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = f"{{{A_NS}}}"
P = f"{{{P_NS}}}"
EMU_PER_IN = 914400.0

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp"}

OPEN_SOURCE_SAFE_FONTS = {
    "Source Han Serif CN",
    "Source Han Sans CN",
    "Maple Mono CN",
    "Mona Sans",
    "Departure Mono",
    "思源宋体 CN",
    "思源黑体 CN",
    "Noto Sans SC",
    "Noto Serif SC",
    "Noto Sans CJK SC",
    "Noto Serif CJK SC",
    "Inter",
    "IBM Plex Sans",
    "Liberation Sans",
}


def hex_to_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i : i + 2], 16) for i in (0, 2, 4))


def rgb_to_hex(rgb):
    return "{:02X}{:02X}{:02X}".format(
        max(0, min(255, int(round(rgb[0])))),
        max(0, min(255, int(round(rgb[1])))),
        max(0, min(255, int(round(rgb[2])))),
    )


def blend_rgb(c1, c2, t):
    return tuple(c1[i] * (1.0 - t) + c2[i] * t for i in range(3))


def rgb_dist(c1, c2):
    return math.sqrt(sum((c1[i] - c2[i]) ** 2 for i in range(3)))


def rel_lum(rgb):
    def lin(c):
        c /= 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = [lin(v) for v in rgb]
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast_ratio(h1, h2):
    l1, l2 = rel_lum(hex_to_rgb(h1)), rel_lum(hex_to_rgb(h2))
    hi, lo = max(l1, l2), min(l1, l2)
    return round((hi + 0.05) / (lo + 0.05), 2)


def _srgb_chan_to_linear(c):
    c /= 255.0
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def _linear_to_srgb_chan(v):
    v = max(0.0, min(1.0, v))
    s = 12.92 * v if v <= 0.0031308 else 1.055 * (v ** (1.0 / 2.4)) - 0.055
    return max(0, min(255, int(round(s * 255.0))))


def srgb_to_oklch(rgb):
    """Convert 8-bit sRGB tuple to perceptual OKLCH (L in [0,1], C >= 0, H in radians)."""
    r = _srgb_chan_to_linear(rgb[0])
    g = _srgb_chan_to_linear(rgb[1])
    b = _srgb_chan_to_linear(rgb[2])
    l = 0.4122214708 * r + 0.5363325363 * g + 0.0514459929 * b
    m = 0.2119034982 * r + 0.6806995451 * g + 0.1073969566 * b
    s = 0.0883024619 * r + 0.2817188376 * g + 0.6299787005 * b
    l_ = math.copysign(abs(l) ** (1.0 / 3.0), l)
    m_ = math.copysign(abs(m) ** (1.0 / 3.0), m)
    s_ = math.copysign(abs(s) ** (1.0 / 3.0), s)
    L = 0.2104542553 * l_ + 0.7936177850 * m_ - 0.0040720468 * s_
    a = 1.9779984951 * l_ - 2.4285922050 * m_ + 0.4505937099 * s_
    b_val = 0.0259040371 * l_ + 0.7827717662 * m_ - 0.8086757660 * s_
    C = math.hypot(a, b_val)
    H = math.atan2(b_val, a)
    return (L, C, H)


def oklch_to_srgb(L, C, H):
    """Convert OKLCH back to clamped 8-bit sRGB tuple, reducing chroma smoothly if out of gamut."""
    a = C * math.cos(H)
    b_val = C * math.sin(H)
    for scale in (1.0, 0.85, 0.7, 0.5, 0.3, 0.0):
        ca = a * scale
        cb = b_val * scale
        l_ = L + 0.3963377774 * ca + 0.2158037573 * cb
        m_ = L - 0.1055613458 * ca - 0.0638541728 * cb
        s_ = L - 0.0894841775 * ca - 1.2914855480 * cb
        l = l_ ** 3
        m = m_ ** 3
        s = s_ ** 3
        r = +4.0767416621 * l - 3.3077115913 * m + 0.2309699292 * s
        g = -1.2684380046 * l + 2.6097574011 * m - 0.3413193965 * s
        b = -0.0041960863 * l - 0.7034186147 * m + 1.7076147010 * s
        if -0.005 <= r <= 1.005 and -0.005 <= g <= 1.005 and -0.005 <= b <= 1.005:
            return (_linear_to_srgb_chan(r), _linear_to_srgb_chan(g), _linear_to_srgb_chan(b))
    v = _linear_to_srgb_chan(L ** 3)
    return (v, v, v)


def _ensure_contrast(fg_rgb, bg_hex, target_cr=4.5, toward_dark=True):
    """Adjust fg_rgb smoothly along the perceptual OKLCH lightness axis until contrast vs bg_hex meets target_cr."""
    h0 = rgb_to_hex(fg_rgb)
    if contrast_ratio(h0, bg_hex) >= target_cr:
        return h0
    L0, C0, H0 = srgb_to_oklch(fg_rgb)
    target_L = 0.14 if toward_dark else 0.985
    for step in range(1, 25):
        t = step / 24.0
        L_cur = L0 * (1.0 - t) + target_L * t
        C_cur = C0 * (1.0 - 0.35 * t)
        cand_rgb = oklch_to_srgb(L_cur, C_cur, H0)
        h = rgb_to_hex(cand_rgb)
        if contrast_ratio(h, bg_hex) >= target_cr:
            return h
    fallback = (14, 17, 23) if toward_dark else (248, 249, 250)
    return rgb_to_hex(fallback)


def oklch_hue_diff_deg(hex1, hex2):
    """Return minimal OKLCH hue angular difference in degrees [0, 180]. Neutral colors (C < 0.03) return 180."""
    _, c1, h1 = srgb_to_oklch(hex_to_rgb(hex1))
    _, c2, h2 = srgb_to_oklch(hex_to_rgb(hex2))
    if c1 < 0.03 or c2 < 0.03:
        return 180.0
    diff = abs(math.degrees(h1 - h2)) % 360.0
    return round(min(diff, 360.0 - diff), 1)


def resolve_non_conflicting_status_color(base_hex, accent2_hex, bg_hex, is_dark, min_deg=18.0):
    """Ensure semantic status color (accent5/accent6) stays >= min_deg away from accent2 in OKLCH hue."""
    if oklch_hue_diff_deg(base_hex, accent2_hex) >= 15.0:
        return _ensure_contrast(hex_to_rgb(base_hex), bg_hex, target_cr=4.5, toward_dark=(not is_dark))
    L_b, C_b, H_b = srgb_to_oklch(hex_to_rgb(base_hex))
    _, _, H_a = srgb_to_oklch(hex_to_rgb(accent2_hex))
    # Signed angular delta from accent2 to base
    delta = (math.degrees(H_b - H_a) + 540.0) % 360.0 - 180.0
    direction = 1.0 if delta >= 0 else -1.0
    target_h = H_a + math.radians(direction * max(min_deg, 22.0))
    shifted_rgb = oklch_to_srgb(L_b, C_b, target_h)
    return _ensure_contrast(shifted_rgb, bg_hex, target_cr=4.5, toward_dark=(not is_dark))


def _clamp_dark_accent_chroma(hex_color, max_chroma=0.18):
    """Per better-colors dark-mode discipline: dampen overly neon accent chroma on dark grounds."""
    L, C, H = srgb_to_oklch(hex_to_rgb(hex_color))
    if C <= max_chroma:
        return hex_color
    return rgb_to_hex(oklch_to_srgb(L, max_chroma, H))


def _semantic_hue_audit(colors):
    d5 = oklch_hue_diff_deg(colors["accent2"], colors["accent5"])
    d6 = oklch_hue_diff_deg(colors["accent2"], colors["accent6"])
    return {
        "accent2_vs_accent5_deg": d5,
        "accent2_vs_accent6_deg": d6,
        "all_pass_15deg": (d5 >= 15.0 and d6 >= 15.0),
    }


def extract_brand_from_pptx(pptx_path):
    with zipfile.ZipFile(pptx_path, "r") as z:
        names = z.namelist()
        pres_root = etree.fromstring(z.read("ppt/presentation.xml"))

        sld_sz = pres_root.find(f"{P}sldSz")
        cx_in = round(int(sld_sz.get("cx", 12192000)) / EMU_PER_IN, 3) if sld_sz is not None else 13.333
        cy_in = round(int(sld_sz.get("cy", 6858000)) / EMU_PER_IN, 3) if sld_sz is not None else 7.5
        ratio = round(cx_in / cy_in, 2) if cy_in else 1.78
        aspect = "16:9" if abs(ratio - 1.78) < 0.05 else ("4:3" if abs(ratio - 1.33) < 0.05 else f"{ratio}:1")

        theme_colors = {}
        theme_name = os.path.splitext(os.path.basename(pptx_path))[0]
        major_fonts = {}
        minor_fonts = {}
        if "ppt/theme/theme1.xml" in names:
            troot = etree.fromstring(z.read("ppt/theme/theme1.xml"))
            if troot.get("name"):
                theme_name = troot.get("name")
            clr = troot.find(f".//{A}clrScheme")
            if clr is not None:
                for child in clr:
                    slot = etree.QName(child).localname
                    srgb = child.find(f"{A}srgbClr")
                    sysc = child.find(f"{A}sysClr")
                    if srgb is not None and srgb.get("val"):
                        theme_colors[slot] = srgb.get("val").upper()
                    elif sysc is not None:
                        theme_colors[slot] = (sysc.get("lastClr") or "000000").upper()

            for bucket, tag in [(major_fonts, "majorFont"), (minor_fonts, "minorFont")]:
                fnode = troot.find(f".//{A}fontScheme/{A}{tag}")
                if fnode is not None:
                    for sub in ("latin", "ea", "cs"):
                        el = fnode.find(f"{A}{sub}")
                        if el is not None and el.get("typeface"):
                            bucket[sub] = el.get("typeface")
                    for fscript in fnode.findall(f"{A}font"):
                        if fscript.get("script") in ("Hans", "Hant") and fscript.get("typeface"):
                            bucket[fscript.get("script")] = fscript.get("typeface")

        srgb_counter = Counter()
        slide_fonts = Counter()
        slide_files = sorted(
            [n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
            key=lambda s: int(re.search(r"slide(\d+)", s).group(1)),
        )
        for sf in slide_files:
            sroot = etree.fromstring(z.read(sf))
            for sc in sroot.findall(f".//{A}srgbClr"):
                v = (sc.get("val") or "").upper()
                if len(v) == 6:
                    srgb_counter[v] += 1
            for tag in ("latin", "ea"):
                for fel in sroot.findall(f".//{A}{tag}"):
                    tf = fel.get("typeface", "").strip()
                    if tf and not tf.startswith("+"):
                        slide_fonts[tf] += 1

        layout_files = sorted(
            [n for n in names if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", n)],
            key=lambda s: int(re.search(r"slideLayout(\d+)", s).group(1)),
        )
        layouts = []
        for lf in layout_files:
            lroot = etree.fromstring(z.read(lf))
            csld = lroot.find(f"{P}cSld")
            lname = csld.get("name", "") if csld is not None else ""
            phs = []
            for sp in lroot.findall(f".//{P}sp"):
                ph = sp.find(f".//{P}ph")
                if ph is not None:
                    cnv = sp.find(f".//{P}cNvPr")
                    phs.append(
                        {
                            "name": cnv.get("name", "") if cnv is not None else "",
                            "type": ph.get("type") or "body(default)",
                            "idx": ph.get("idx") or "",
                        }
                    )
            layouts.append({"part": lf, "name": lname, "placeholder_count": len(phs), "placeholders": phs})

        defaults = {
            "lt1": "F8F9FA",
            "dk1": "111318",
            "lt2": "EBEEF2",
            "dk2": "1F2937",
            "accent1": "1F2937",
            "accent2": "2563EB",
            "accent3": "525C68",
            "accent4": "BCC4CE",
            "accent5": "157347",
            "accent6": "B42318",
            "hlink": "1D4ED8",
            "folHlink": "525C68",
        }
        resolved_colors = {k: theme_colors.get(k, defaults[k]) for k in defaults}
        body_contrast = contrast_ratio(resolved_colors["dk1"], resolved_colors["lt1"])
        polarity = "dark" if rel_lum(hex_to_rgb(resolved_colors["lt1"])) < 0.35 else "light"

        detected_fonts = set(major_fonts.values()) | set(minor_fonts.values()) | set(slide_fonts.keys())
        non_os_fonts = sorted(f for f in detected_fonts if f and f not in OPEN_SOURCE_SAFE_FONTS)

        suggested_head = major_fonts.get("Hans") or major_fonts.get("ea") or major_fonts.get("latin") or "Source Han Serif CN"
        suggested_body = minor_fonts.get("Hans") or minor_fonts.get("ea") or minor_fonts.get("latin") or "Source Han Sans CN"
        safe_head = suggested_head if suggested_head in OPEN_SOURCE_SAFE_FONTS else "Source Han Serif CN"
        safe_body = suggested_body if suggested_body in OPEN_SOURCE_SAFE_FONTS else "Source Han Sans CN"

        return {
            "source_kind": "pptx",
            "source_file": os.path.abspath(pptx_path),
            "polarity": polarity,
            "canvas": {"width_in": cx_in, "height_in": cy_in, "aspect": aspect},
            "slide_count": len(slide_files),
            "layout_count": len(layouts),
            "theme": {
                "name": re.sub(r"[^A-Za-z0-9_\-]", "", theme_name) or "ExtractedBrand",
                "headFontFace": safe_head,
                "bodyFontFace": safe_body,
                "colors": resolved_colors,
            },
            "audit": {
                "dk1_on_lt1_contrast": body_contrast,
                "wcag_aa_body_pass": body_contrast >= 4.5,
                "semantic_hue_separation": _semantic_hue_audit(resolved_colors),
                "raw_major_fonts": major_fonts,
                "raw_minor_fonts": minor_fonts,
                "top_slide_srgb_colors": [{"hex": h, "count": c} for h, c in srgb_counter.most_common(12)],
                "top_slide_explicit_fonts": [{"font": f, "count": c} for f, c in slide_fonts.most_common(10)],
                "non_open_source_fonts_warning": non_os_fonts,
                "recommended_open_source_pair": {"headFontFace": safe_head, "bodyFontFace": safe_body},
            },
            "layouts": layouts,
        }


def _extract_palette_from_pil_images(images, source_path, source_kind):
    """Cluster dominant colors from one or more PIL Images and synthesize WCAG-calibrated 12 OOXML slots."""
    first_w, first_h = images[0].size
    ratio = round(first_w / first_h, 2) if first_h else 1.78
    aspect = "16:9" if abs(ratio - 1.78) < 0.08 else ("4:3" if abs(ratio - 1.33) < 0.08 else f"{ratio}:1")

    # Combine resized frames side-by-side into one sampling mosaic for uniform median-cut quantization
    thumbs = []
    border_pixels = []
    for im in images:
        rgb = im.convert("RGB")
        tw = min(320, rgb.width)
        th = max(1, round(rgb.height * tw / rgb.width))
        sm = rgb.resize((tw, th), Image.Resampling.LANCZOS)
        thumbs.append(sm)
        px = sm.load()
        band = max(2, min(tw, th) // 18)
        for x in range(tw):
            for y in list(range(band)) + list(range(th - band, th)):
                border_pixels.append(px[x, y])
        for y in range(th):
            for x in list(range(band)) + list(range(tw - band, tw)):
                border_pixels.append(px[x, y])

    mosaic_w = sum(t.width for t in thumbs)
    mosaic_h = max(t.height for t in thumbs)
    mosaic = Image.new("RGB", (mosaic_w, mosaic_h), (255, 255, 255))
    cur_x = 0
    for t in thumbs:
        mosaic.paste(t, (cur_x, 0))
        cur_x += t.width

    q = mosaic.quantize(colors=24, method=Image.Quantize.MEDIANCUT)
    pal = q.getpalette()
    counts = q.getcolors(maxcolors=64) or []
    total_px = sum(c for c, _ in counts) or 1

    clusters = []
    for cnt, idx in sorted(counts, key=lambda x: -x[0]):
        rgb = (pal[idx * 3], pal[idx * 3 + 1], pal[idx * 3 + 2])
        h_val, s_val, v_val = colorsys.rgb_to_hsv(rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0)
        clusters.append(
            {
                "rgb": rgb,
                "hex": rgb_to_hex(rgb),
                "share": round(cnt / total_px * 100.0, 2),
                "lum": rel_lum(rgb),
                "hsv": (h_val, s_val, v_val),
            }
        )

    # Determine backdrop by majority vote among sampled outer-border pixels (avoids dark+light PDF averaging into grey)
    border_votes = Counter()
    for bp in border_pixels[::3]:
        nearest_i = min(range(len(clusters)), key=lambda i: rgb_dist(clusters[i]["rgb"], bp))
        border_votes[nearest_i] += 1
    backdrop_cluster = clusters[border_votes.most_common(1)[0][0]] if border_votes else clusters[0]
    is_dark = backdrop_cluster["lum"] < 0.35

    if is_dark:
        lt1_rgb = backdrop_cluster["rgb"] if backdrop_cluster["lum"] <= 0.14 else blend_rgb(backdrop_cluster["rgb"], (16, 19, 24), 0.45)
        lt1_hex = rgb_to_hex(lt1_rgb)
        dk1_hex = _ensure_contrast((244, 246, 248), lt1_hex, target_cr=10.0, toward_dark=False)
        dk1_rgb = hex_to_rgb(dk1_hex)
        lt2_hex = rgb_to_hex(blend_rgb(lt1_rgb, (255, 255, 255), 0.08))
        dk2_hex = rgb_to_hex(blend_rgb(lt1_rgb, (0, 0, 0), 0.25))
    else:
        lt1_rgb = backdrop_cluster["rgb"] if backdrop_cluster["lum"] >= 0.78 else blend_rgb(backdrop_cluster["rgb"], (248, 249, 250), 0.65)
        lt1_hex = rgb_to_hex(lt1_rgb)
        # Prefer low-saturation dark ink clusters for body text so chromatic brand colors stay in accent slots
        neutral_dark = [c for c in clusters if c["lum"] < 0.16 and c["hsv"][1] < 0.35]
        dark_candidates = neutral_dark or [c for c in clusters if c["lum"] < 0.16]
        ink_rgb = min(dark_candidates, key=lambda c: c["lum"])["rgb"] if dark_candidates else (20, 24, 31)
        dk1_hex = _ensure_contrast(ink_rgb, lt1_hex, target_cr=10.0, toward_dark=True)
        dk1_rgb = hex_to_rgb(dk1_hex)
        lt2_hex = rgb_to_hex(blend_rgb(lt1_rgb, dk1_rgb, 0.055))
        deep_brand = [c for c in clusters if 0.01 <= c["lum"] <= 0.25 and c["share"] >= 0.5]
        dk2_rgb = max(deep_brand, key=lambda c: c["share"] * (0.6 + c["hsv"][1]))["rgb"] if deep_brand else dk1_rgb
        dk2_hex = rgb_to_hex(dk2_rgb)

    # Chromatic accent candidates (exclude near-background, near-neutral, and near-black shades)
    chroma = [
        c for c in clusters
        if c["hsv"][1] >= 0.30 and c["hsv"][2] >= 0.28 and c["share"] >= 0.12 and rgb_dist(c["rgb"], lt1_rgb) >= 45
    ]

    if chroma:
        # Highlight accent2: punchiest high-saturation accent color from the reference
        acc2_cand = max(chroma, key=lambda c: c["hsv"][1] * (0.5 + min(c["share"], 10.0) / 10.0))
        acc2_raw = _clamp_dark_accent_chroma(rgb_to_hex(acc2_cand["rgb"]), max_chroma=0.18) if is_dark else rgb_to_hex(acc2_cand["rgb"])
        accent2_hex = _ensure_contrast(hex_to_rgb(acc2_raw), lt1_hex, target_cr=3.1, toward_dark=(not is_dark))
        # Primary structural accent1: distinct deep structural color (prefer dark brand tone on light canvas)
        acc2_rgb = hex_to_rgb(accent2_hex)
        distinct_chroma = [c for c in chroma if rgb_dist(c["rgb"], acc2_rgb) >= 70 and c["lum"] <= 0.35]
        if distinct_chroma:
            acc1_cand = max(distinct_chroma, key=lambda c: c["share"])
            accent1_hex = _ensure_contrast(acc1_cand["rgb"], lt1_hex, target_cr=4.5, toward_dark=(not is_dark))
        else:
            accent1_hex = dk2_hex if not is_dark else _ensure_contrast((180, 195, 215), lt1_hex, target_cr=4.5, toward_dark=False)
        accent_fallback_note = None
    else:
        accent1_hex = dk2_hex if not is_dark else _ensure_contrast((180, 195, 215), lt1_hex, target_cr=4.5, toward_dark=False)
        accent2_hex = "2563EB" if not is_dark else "60A5FA"
        accent_fallback_note = "参考图偏向黑白/低饱和单色，已自动补配克制点睛色"

    accent3_hex = _ensure_contrast(blend_rgb(lt1_rgb, dk1_rgb, 0.58), lt1_hex, target_cr=4.6, toward_dark=(not is_dark))
    accent4_hex = rgb_to_hex(blend_rgb(lt1_rgb, dk1_rgb, 0.22))
    base_acc5 = "34D399" if is_dark else "157347"
    base_acc6 = "F87171" if is_dark else "B42318"
    accent5_hex = resolve_non_conflicting_status_color(base_acc5, accent2_hex, lt1_hex, is_dark)
    accent6_hex = resolve_non_conflicting_status_color(base_acc6, accent2_hex, lt1_hex, is_dark)

    resolved_colors = {
        "lt1": lt1_hex,
        "dk1": dk1_hex,
        "lt2": lt2_hex,
        "dk2": dk2_hex,
        "accent1": accent1_hex,
        "accent2": accent2_hex,
        "accent3": accent3_hex,
        "accent4": accent4_hex,
        "accent5": accent5_hex,
        "accent6": accent6_hex,
        "hlink": accent2_hex,
        "folHlink": accent3_hex,
    }
    body_contrast = contrast_ratio(dk1_hex, lt1_hex)
    base_name = re.sub(r"[^A-Za-z0-9_\-]", "", os.path.splitext(os.path.basename(source_path))[0]) or "RefPalette"

    audit = {
        "dk1_on_lt1_contrast": body_contrast,
        "wcag_aa_body_pass": body_contrast >= 4.5,
        "semantic_hue_separation": _semantic_hue_audit(resolved_colors),
        "raw_major_fonts": {},
        "raw_minor_fonts": {},
        "top_slide_srgb_colors": [{"hex": c["hex"], "count": f"{c['share']}%"} for c in clusters[:10]],
        "top_slide_explicit_fonts": [],
        "non_open_source_fonts_warning": [],
        "recommended_open_source_pair": {"headFontFace": "Source Han Serif CN", "bodyFontFace": "Source Han Sans CN"},
    }
    if accent_fallback_note:
        audit["palette_note"] = accent_fallback_note

    return {
        "source_kind": source_kind,
        "source_file": os.path.abspath(source_path),
        "polarity": "dark" if is_dark else "light",
        "canvas": {"width_in": 13.333, "height_in": 7.5, "aspect": aspect, "source_px": [first_w, first_h]},
        "slide_count": len(images),
        "layout_count": 0,
        "theme": {
            "name": base_name,
            "headFontFace": "Source Han Serif CN",
            "bodyFontFace": "Source Han Sans CN",
            "colors": resolved_colors,
        },
        "audit": audit,
        "layouts": [],
    }


def extract_brand_from_image(image_path):
    with Image.open(image_path) as im:
        return _extract_palette_from_pil_images([im.copy()], image_path, "image")


def extract_brand_from_pdf(pdf_path, max_pages=3):
    pdftoppm = shutil.which("pdftoppm") or ("/opt/homebrew/bin/pdftoppm" if os.path.exists("/opt/homebrew/bin/pdftoppm") else None)
    if not pdftoppm:
        raise RuntimeError("Poppler `pdftoppm` not found. Install poppler (`brew install poppler`) to extract palettes from PDFs.")
    with tempfile.TemporaryDirectory(prefix="brand_pdf_") as tmpdir:
        prefix = os.path.join(tmpdir, "page")
        res = subprocess.run(
            [pdftoppm, "-png", "-r", "96", "-f", "1", "-l", str(max_pages), pdf_path, prefix],
            capture_output=True,
            text=True,
        )
        if res.returncode != 0:
            raise RuntimeError(f"pdftoppm failed on {pdf_path}: {res.stderr.strip()}")
        pngs = sorted(glob.glob(os.path.join(tmpdir, "page-*.png")))
        if not pngs:
            raise RuntimeError(f"No pages rendered from PDF: {pdf_path}")
        imgs = []
        for p in pngs:
            with Image.open(p) as im:
                imgs.append(im.copy())
        return _extract_palette_from_pil_images(imgs, pdf_path, "pdf")


def extract_brand(input_path):
    if not os.path.isfile(input_path):
        raise FileNotFoundError(f"Input file not found: {input_path}")
    ext = os.path.splitext(input_path)[1].lower()
    if ext == ".pptx":
        return extract_brand_from_pptx(input_path)
    if ext in IMAGE_EXTS:
        return extract_brand_from_image(input_path)
    if ext == ".pdf":
        return extract_brand_from_pdf(input_path)
    raise ValueError(f"Unsupported input type '{ext}'. Supported: .pptx, .png, .jpg, .jpeg, .webp, .pdf")


def render_markdown(profile):
    t = profile["theme"]
    a = profile["audit"]
    kind = profile.get("source_kind", "pptx")
    kind_label = {"pptx": "PPTX 原稿", "image": "参考截图/图片", "pdf": "参考 PDF"}.get(kind, kind)
    hue_sep = a.get("semantic_hue_separation") or {}
    hue_line = (
        f"- **语义色相隔离（OKLCH ≥ 15°）**：accent2 vs 涨 `accent5` = `{hue_sep.get('accent2_vs_accent5_deg')}°`｜"
        f"vs 跌 `accent6` = `{hue_sep.get('accent2_vs_accent6_deg')}°`（{'通过' if hue_sep.get('all_pass_15deg') else '接近，需叠加 ▲+/▼− 符号区分'}）"
    )
    lines = [
        f"# 品牌资产提炼报告：{t['name']}",
        "",
        f"- **来源类型**：{kind_label}（明暗基调：`{profile.get('polarity', 'light')}`）",
        f"- **源文件**：`{profile['source_file']}`",
        f"- **画布规格**：`{profile['canvas']['width_in']} × {profile['canvas']['height_in']} in`（参考比例 `{profile['canvas']['aspect']}`）",
        f"- **采样页数 / 母版版式数**：{profile['slide_count']} 页 / {profile['layout_count']} 个版式",
        f"- **主底对比度（dk1 / lt1）**：`{a['dk1_on_lt1_contrast']}:1`（WCAG AA ≥ 4.5:1：{'通过' if a['wcag_aa_body_pass'] else '未达标，需调深文字或提亮底色'}）",
        hue_line,
        "",
        "## 一、提炼的 12 槽位主题色（可直接传入 `polish_ooxml.py --theme` / `generate_theme_skins.py`）",
        "",
        "| 槽位 | 色值 | 建议用途 |",
        "| --- | --- | --- |",
    ]
    slot_desc = {
        "lt1": "主底色（浅色页背景 / 深色主题基底）",
        "dk1": "主正文与标题文字色",
        "lt2": "卡片底色 / 次级层次面",
        "dk2": "封面 / 章节过渡 / 封底深色主背景",
        "accent1": "品牌主色（柱图主系列 / 核心卡片）",
        "accent2": "点睛强调色（控量 ≤ 2% 面积）",
        "accent3": "次要说明文字 / 坐标轴标签",
        "accent4": "细分隔线 / 弱化辅助色",
        "accent5": "正向增长语义色",
        "accent6": "负向风险/下降语义色",
        "hlink": "超链接色",
        "folHlink": "已访问链接色",
    }
    for k, v in t["colors"].items():
        lines.append(f"| `{k}` | `#{v}` | {slot_desc.get(k, '')} |")

    if a.get("palette_note"):
        lines.extend(["", f"> 配色说明：{a['palette_note']}"])

    if a["top_slide_srgb_colors"]:
        sec_title = "## 二、原稿页面中检测到的高频硬编码 `srgbClr`" if kind == "pptx" else "## 二、参考图视觉聚类提取的主要色群"
        lines.extend(["", sec_title, ""])
        for item in a["top_slide_srgb_colors"][:8]:
            suffix = f"（占比 {item['count']}）" if isinstance(item["count"], str) else f"（出现 {item['count']} 次）"
            lines.append(f"- `#{item['hex']}`{suffix}")

    lines.extend([
        "",
        "## 三、字体合规审计与开源替换建议",
        "",
        f"- **原稿主题标题字**：`{json.dumps(a['raw_major_fonts'], ensure_ascii=False)}`",
        f"- **原稿主题正文字**：`{json.dumps(a['raw_minor_fonts'], ensure_ascii=False)}`",
        f"- **建议商用开源字体对（SIL OFL 1.1）**：标题 `{t['headFontFace']}` / 正文 `{t['bodyFontFace']}`",
    ])
    if a["non_open_source_fonts_warning"]:
        lines.append(
            f"- **⚠️ 非开源/潜在版权风险字体警告**：`{', '.join(a['non_open_source_fonts_warning'])}`（对外售卖模板时须替换为思源宋体/思源黑体）"
        )

    if profile["layouts"]:
        lines.extend(["", "## 四、原稿母版版式清单", "", "| 序号 | 版式名称 | 占位符数量 |", "| --- | --- | --- |"])
        for idx, lo in enumerate(profile["layouts"], 1):
            lines.append(f"| {idx} | `{lo['name'] or '(未命名)'}` | {lo['placeholder_count']} |")

    return "\n".join(lines) + "\n"


def main():
    parser = argparse.ArgumentParser(description="Extract Brand Profile (12 WCAG theme colors, fonts, layouts) from .pptx, image, or .pdf.")
    parser.add_argument("input_path", help="Source .pptx, .png/.jpg/.webp, or .pdf file to analyze")
    parser.add_argument("--out-json", help="Optional output path for brand_profile.json")
    parser.add_argument("--out-md", help="Optional output path for brand_profile.md")
    args = parser.parse_args()

    profile = extract_brand(args.input_path)
    if args.out_json:
        os.makedirs(os.path.dirname(os.path.abspath(args.out_json)), exist_ok=True)
        with open(args.out_json, "w", encoding="utf-8") as f:
            json.dump(profile, f, ensure_ascii=False, indent=2)
        print(f"Wrote JSON brand profile: {args.out_json}")

    md = render_markdown(profile)
    if args.out_md:
        os.makedirs(os.path.dirname(os.path.abspath(args.out_md)), exist_ok=True)
        with open(args.out_md, "w", encoding="utf-8") as f:
            f.write(md)
        print(f"Wrote Markdown brand report: {args.out_md}")

    if not args.out_json and not args.out_md:
        print(json.dumps(profile, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
