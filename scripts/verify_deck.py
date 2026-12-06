#!/usr/bin/env python3
"""
Generic Automated Binary Verification (V01–V25) for commercial-pptx-studio.
Supports ANY slide count, ANY theme palette (read dynamically from theme1.xml),
optional disclaimer check (--require-disclaimer, default False), and rendered 1920x1080 PNG metrics.

Usage:
  python verify_deck.py <pptx_path> <preview_dir> [--require-disclaimer] \
    [--expected-layouts-json layouts.json] [--allow-roundrect]
"""

import argparse
import glob
import json
import math
import os
import re
import sys
import zipfile
from collections import defaultdict
from lxml import etree
from PIL import Image

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = f"{{{A_NS}}}"
C = f"{{{C_NS}}}"
P = f"{{{P_NS}}}"

EMU_PER_IN = 914400.0
EMU_PER_PT = 12700.0

COL_STARTS = [round(0.667 + i * 1.02, 3) for i in range(12)]
COL_ENDS = [round(0.667 + i * 1.02 + 0.78, 3) for i in range(12)]
GRID_EDGES = sorted(set(COL_STARTS + COL_ENDS))

BANNED_BRANDS = [
    "淘宝", "天猫", "京东", "拼多多", "抖音", "快手", "小红书", "唯品会", "得物",
    "阿里", "腾讯", "字节", "华为", "小米", "耐克", "阿迪", "优衣库", "ZARA", "H&M",
]


def srgb_to_lab(r, g, b):
    def lin(c):
        c /= 255.0
        return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4
    rl, gl, bl = lin(r), lin(g), lin(b)
    x = (rl * 0.4124564 + gl * 0.3575761 + bl * 0.1804375) / 0.95047
    y = (rl * 0.2126729 + gl * 0.7151522 + bl * 0.0721750) / 1.00000
    z = (rl * 0.0193339 + gl * 0.1191920 + bl * 0.9503041) / 1.08883
    def f(t):
        return t ** (1 / 3) if t > 0.008856 else (7.787 * t) + 16 / 116
    fx, fy, fz = f(x), f(y), f(z)
    return (116 * fy - 16, 500 * (fx - fy), 200 * (fy - fz))


def delta_e(c1, c2):
    l1, a1, b1 = srgb_to_lab(*c1)
    l2, a2, b2 = srgb_to_lab(*c2)
    return math.sqrt((l1 - l2) ** 2 + (a1 - a2) ** 2 + (b1 - b2) ** 2)


def hex_to_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def rel_lum(rgb):
    def lin(c):
        c /= 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = [lin(v) for v in rgb]
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast_ratio(h1, h2):
    l1, l2 = rel_lum(hex_to_rgb(h1)), rel_lum(hex_to_rgb(h2))
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def near_grid(val, tol=0.025):
    return any(abs(val - g) <= tol for g in GRID_EDGES)


def get_bbox_in(sp):
    xfrm = sp.find(f".//{A}xfrm")
    if xfrm is None:
        return None
    off, ext = xfrm.find(f"{A}off"), xfrm.find(f"{A}ext")
    if off is None or ext is None:
        return None
    return (
        round(int(off.get("x", 0)) / EMU_PER_IN, 3),
        round(int(off.get("y", 0)) / EMU_PER_IN, 3),
        round(int(ext.get("cx", 0)) / EMU_PER_IN, 3),
        round(int(ext.get("cy", 0)) / EMU_PER_IN, 3),
    )


def get_shape_name(el):
    cNvPr = el.find(f".//{P}cNvPr")
    return cNvPr.get("name", "") if cNvPr is not None else ""


def is_placeholder(el):
    return el.find(f".//{P}ph") is not None


def layout_bg_slot(lroot):
    bg = lroot.find(f".//{P}bg//{A}schemeClr")
    return bg.get("val") if bg is not None else "bg1"


def verify(pptx_path, preview_dir, require_disclaimer=False, expected_layouts=None, allow_roundrect=False, deck_mode="data_report"):
    issues = defaultdict(list)
    is_art_mode = deck_mode in ("visual_art", "hybrid")

    with zipfile.ZipFile(pptx_path, "r") as z:
        names = z.namelist()
        pres_root = etree.fromstring(z.read("ppt/presentation.xml"))
        theme_root = etree.fromstring(z.read("ppt/theme/theme1.xml"))

        theme_colors = {}
        clr_scheme = theme_root.find(f".//{A}clrScheme")
        for child in clr_scheme:
            slot = etree.QName(child).localname
            srgb = child.find(f"{A}srgbClr")
            if srgb is not None:
                theme_colors[slot] = srgb.get("val").upper()
            else:
                sysc = child.find(f"{A}sysClr")
                if sysc is not None:
                    theme_colors[slot] = (sysc.get("lastClr") or "000000").upper()
        theme_colors["tx1"] = theme_colors.get("dk1", "1A1A1A")
        theme_colors["tx2"] = theme_colors.get("dk2", "17243E")
        theme_colors["bg1"] = theme_colors.get("lt1", "F6F3EC")
        theme_colors["bg2"] = theme_colors.get("lt2", "ECE7DC")

        slide_files = sorted(
            [n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
            key=lambda s: int(re.search(r"slide(\d+)", s).group(1)),
        )
        layout_files = sorted(
            [n for n in names if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", n)],
            key=lambda s: int(re.search(r"slideLayout(\d+)", s).group(1)),
        )
        master_files = [n for n in names if re.match(r"^ppt/slideMasters/slideMaster\d+\.xml$", n)]
        chart_files = sorted(
            [n for n in names if re.match(r"^ppt/charts/chart\d+\.xml$", n)],
            key=lambda s: int(re.search(r"chart(\d+)", s).group(1)),
        )
        embed_files = [n for n in names if n.startswith("ppt/embeddings/")]
        media_files = [n for n in names if n.startswith("ppt/media/")]

        layout_info = {}
        for lf in layout_files:
            lroot = etree.fromstring(z.read(lf))
            csld = lroot.find(f"{P}cSld")
            lname = csld.get("name", "") if csld is not None else ""
            layout_info[lf] = {"name": lname, "root": lroot, "bg_slot": layout_bg_slot(lroot)}

        slide_to_layout = {}
        for sf in slide_files:
            rel_path = sf.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            rroot = etree.fromstring(z.read(rel_path))
            for rel in rroot:
                if "slideLayout" in (rel.get("Type") or ""):
                    slide_to_layout[sf] = rel.get("Target", "").replace("../", "ppt/")

        # V01: Canvas size
        sldSz = pres_root.find(f"{P}sldSz")
        cx_in = int(sldSz.get("cx")) / EMU_PER_IN
        cy_in = int(sldSz.get("cy")) / EMU_PER_IN
        if abs(cx_in - 13.333) > 0.005 or abs(cy_in - 7.5) > 0.005:
            issues["V01"].append(f"Canvas {cx_in:.3f}x{cy_in:.3f}in != 13.333x7.5in")

        # V02, V03, V04, V09, V10, V11 across all XMLs
        xml_targets = slide_files + layout_files + master_files + chart_files
        allowed_fonts = {
            "Source Han Serif CN", "Source Han Sans CN",
            "+mj-lt", "+mj-ea", "+mj-cs", "+mn-lt", "+mn-ea", "+mn-cs",
            "思源宋体 CN", "思源黑体 CN",
        }
        banned_weights = ("Light", "Medium", "SemiBold", "Heavy", "ExtraLight", "Thin", "Black")
        min_sz_found = 999999

        for xf in xml_targets:
            root = etree.fromstring(z.read(xf))
            is_chart = xf.startswith("ppt/charts/")

            for el in root.iter(f"{A}rPr", f"{A}defRPr", f"{A}endParaRPr"):
                sz = el.get("sz")
                if sz is not None:
                    v = int(sz)
                    min_sz_found = min(min_sz_found, v)
                    if v < 1200:
                        issues["V02"].append(f"{xf}: sz={v/100:.1f}pt < 12pt")

            for tag in ("latin", "ea", "cs", "buFont"):
                for fel in root.findall(f".//{A}{tag}"):
                    tf = fel.get("typeface", "")
                    if not tf:
                        continue
                    if any(w.lower() in tf.lower() for w in banned_weights):
                        issues["V03"].append(f"{xf}: banned weight font '{tf}'")
                    if tf not in allowed_fonts:
                        issues["V03"].append(f"{xf}: non-whitelisted font '{tf}'")

            srgbs = root.findall(f".//{A}srgbClr")
            if srgbs:
                issues["V04"].append(f"{xf}: {len(srgbs)} srgbClr found (e.g. {srgbs[0].get('val')})")

            allowed_w = {6350, 9525, 19050, 28575} if is_chart else ({6350, 7620, 9525, 12700, 19050, 25400, 31750} if is_art_mode else {6350, 9525})
            for ln in root.findall(f".//{A}ln"):
                if ln.find(f"{A}noFill") is not None:
                    continue
                w = ln.get("w")
                if w is not None and int(w) not in allowed_w:
                    issues["V09"].append(f"{xf}: line width {int(w)/EMU_PER_PT:.2f}pt (w={w}) not allowed")

            for bad in ("gradFill", "outerShdw", "innerShdw", "glow", "reflection", "scene3d", "sp3d"):
                found = root.findall(f".//{A}{bad}")
                if found:
                    issues["V10"].append(f"{xf}: banned effect <a:{bad}> ({len(found)})")
            if is_chart:
                for bad3d in ("bar3DChart", "line3DChart", "pie3DChart", "view3D"):
                    if root.findall(f".//{C}{bad3d}"):
                        issues["V10"].append(f"{xf}: 3D chart element <c:{bad3d}>")

            if not allow_roundrect and not is_art_mode:
                for prst in root.findall(f".//{A}prstGeom"):
                    if prst.get("prst") == "roundRect":
                        issues["V11"].append(f"{xf}: roundRect shape found")
            if not is_art_mode and root.findall(f".//{P}pic"):
                issues["V11"].append(f"{xf}: image <p:pic> found")

        if not is_art_mode and media_files:
            issues["V11"].append(f"Embedded media files found: {media_files}")

        for tag in ("majorFont", "minorFont"):
            fnode = theme_root.find(f".//{A}fontScheme/{A}{tag}")
            for sub in ("latin", "ea"):
                el = fnode.find(f"{A}{sub}")
                tf = el.get("typeface", "") if el is not None else ""
                if tf not in ("Source Han Serif CN", "Source Han Sans CN"):
                    issues["V03"].append(f"theme1.xml {tag}/{sub}='{tf}'")
            for fscript in fnode.findall(f"{A}font"):
                if fscript.get("script") in ("Hans", "Hant"):
                    tf = fscript.get("typeface", "")
                    if tf not in ("Source Han Serif CN", "Source Han Sans CN"):
                        issues["V03"].append(f"theme1.xml {tag}/font[{fscript.get('script')}]='{tf}'")

        chart_count_slides = 0
        table_count_slides = 0
        slide_meta = []

        for idx, sf in enumerate(slide_files):
            pnum = idx + 1
            sroot = etree.fromstring(z.read(sf))
            lf = slide_to_layout.get(sf)
            linfo = layout_info[lf]
            lname = linfo["name"]
            lroot = linfo["root"]
            bg_slot = linfo["bg_slot"]
            bg_hex = theme_colors.get(bg_slot, theme_colors["lt1"])
            is_cover_sec_end = any(k in lname for k in ("封面", "章节", "封底"))
            slide_meta.append((pnum, bg_hex, is_cover_sec_end))

            if expected_layouts and idx < len(expected_layouts) and lname != expected_layouts[idx]:
                issues["V05"].append(f"P{pnum:02d}: layout '{lname}' != '{expected_layouts[idx]}'")
            elif not lname or lname == "DEFAULT":
                issues["V05"].append(f"P{pnum:02d}: unnamed/DEFAULT layout '{lname}'")

            fix_boxes = []
            for sp in sroot.findall(f".//{P}spTree/{P}sp"):
                if not is_placeholder(sp) and sp.find(f".//{P}txBody") is not None:
                    nm = get_shape_name(sp)
                    if not nm.startswith("FIX_"):
                        issues["V05"].append(f"P{pnum:02d}: non-PH textbox '{nm}' does not start with FIX_")
                    else:
                        fix_boxes.append(nm)
            if len(fix_boxes) > 2:
                issues["V05"].append(f"P{pnum:02d}: {len(fix_boxes)} FIX_ boxes (> 2)")

            all_slide_texts = []
            l1_count = 0
            accent2_els = 0
            has_header_line = False
            has_disclaimer = False
            has_slidenum = False
            has_brow = False

            for src_label, tree in [("layout", lroot), ("slide", sroot)]:
                for el in (list(tree.findall(f".//{P}spTree/{P}sp"))
                           + list(tree.findall(f".//{P}spTree/{P}cxnSp"))
                           + list(tree.findall(f".//{P}spTree/{P}graphicFrame"))):
                    nm = get_shape_name(el)
                    bb = get_bbox_in(el)
                    ph_el = el.find(f".//{P}ph")
                    ph_type = ph_el.get("type", "") if ph_el is not None else ""
                    if ph_type == "sldNum":
                        has_slidenum = True
                    if nm == "PH_眉标" and src_label == "slide":
                        has_brow = True
                    if nm == "DECO_页眉通栏线":
                        has_header_line = True

                    txt = "".join(t.text or "" for t in el.findall(f".//{A}t"))
                    if "示例数据" in txt or "请替换" in txt:
                        has_disclaimer = True
                    if src_label == "slide" and txt:
                        all_slide_texts.append((nm, txt, el))

                    if src_label == "layout" and not is_placeholder(el):
                        if any(sc.get("val") == "accent2" for sc in el.findall(f".//{A}schemeClr")):
                            accent2_els += 1
                    if src_label == "slide":
                        if any(sc.get("val") == "accent2" for sc in el.findall(f".//{A}schemeClr")):
                            accent2_els += 1

                    if bb is not None and (src_label == "slide" or not is_placeholder(el)):
                        x, y, w, h = bb
                        x2, y2 = round(x + w, 3), round(y + h, 3)
                        is_footer = y >= 6.88
                        is_art_layout = lname.startswith("A")
                        is_bleed_deco = nm.startswith("DECO_构成") or nm.startswith("ART_")
                        if is_art_mode and is_art_layout:
                            if not is_bleed_deco:
                                if x < 0.45 or x2 > 12.88:
                                    issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: x=[{x},{x2}] outside art safe zone")
                                if y < 0.45 or y2 > 7.30:
                                    issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: y=[{y},{y2}] outside art safe zone")
                        else:
                            if x < 0.647 or x2 > 12.687:
                                issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: x=[{x},{x2}] outside [0.667,12.667]")
                            if is_footer:
                                if y < 6.88 or y2 > 7.25:
                                    issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: footer y=[{y},{y2}] outside [6.90,7.225]")
                            else:
                                if y < 0.58 or y2 > 6.62:
                                    issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: body y=[{y},{y2}] outside [0.60,6.60]")

                            is_short_bar = nm.startswith("DECO_") and "短块" in nm
                            is_dot = nm.startswith("DECO_节点_")
                            is_gutter_line = nm in ("DECO_双图竖线", "DECO_矩阵竖线")
                            if is_short_bar or is_dot:
                                if not near_grid(x):
                                    issues["V06"].append(f"P{pnum:02d} {nm}: left x={x} not on grid")
                            elif is_gutter_line:
                                pass
                            elif w == 0:
                                if not near_grid(x):
                                    issues["V06"].append(f"P{pnum:02d} {nm}: vertical line x={x} not on grid")
                            else:
                                if not near_grid(x) or not near_grid(x2):
                                    issues["V06"].append(f"P{pnum:02d} ({src_label}) {nm}: x=[{x},{x2}] not on grid")

            body_bullet_count = 0
            for nm, txt, el in all_slide_texts:
                for b in BANNED_BRANDS:
                    if b in txt:
                        issues["V25"].append(f"P{pnum:02d} {nm}: real brand '{b}' found")

                has_l1_in_shape = False
                for r in el.findall(f".//{A}r"):
                    rpr = r.find(f"{A}rPr")
                    sz_str = rpr.get("sz") if rpr is not None else None
                    sz_pt = int(sz_str) / 100.0 if sz_str else None
                    if sz_pt is None and is_placeholder(el):
                        ph = el.find(f".//{P}ph")
                        ph_idx = ph.get("idx")
                        for lsp in lroot.findall(f".//{P}spTree/{P}sp"):
                            lph = lsp.find(f".//{P}ph")
                            if lph is not None and lph.get("idx") == ph_idx:
                                dpr = lsp.find(f".//{A}defRPr") or lsp.find(f".//{A}rPr")
                                if dpr is not None and dpr.get("sz"):
                                    sz_pt = int(dpr.get("sz")) / 100.0
                                break
                    if sz_pt is not None and sz_pt >= 96.0:
                        has_l1_in_shape = True
                    sc = rpr.find(f"{A}solidFill/{A}schemeClr") if rpr is not None else None
                    if sc is not None:
                        cslot = sc.get("val")
                        if not is_art_mode and cslot == "accent2" and sz_pt is not None and sz_pt < 24.0:
                            issues["V18"].append(f"P{pnum:02d} {nm}: accent2 text at {sz_pt}pt < 24pt")
                        chex = theme_colors.get(cslot)
                        if chex:
                            cr = contrast_ratio(chex, bg_hex)
                            req = 3.0 if (sz_pt is not None and sz_pt >= 24.0) else 4.5
                            if cr < req:
                                issues["V18"].append(f"P{pnum:02d} {nm}: contrast {cslot}({chex}) on {bg_hex} = {cr:.2f} < {req}")
                if has_l1_in_shape:
                    l1_count += 1

                if nm == "PH_标题":
                    lines = [
                        "".join(t.text or "" for t in p.findall(f".//{A}t")).strip()
                        for p in el.findall(f".//{A}p")
                    ]
                    lines = [ln for ln in lines if ln]
                    if len(lines) > 2:
                        issues["V17"].append(f"P{pnum:02d} title has {len(lines)} lines (>2)")
                    for ln in lines:
                        if len(ln) > 20 and len(re.findall(r"[\u4e00-\u9fff]", ln)) > 18:
                            issues["V17"].append(f"P{pnum:02d} title line >18 hanzi: '{ln}'")
                if nm.startswith("PH_正文") or nm.startswith("PH_要点正文"):
                    paras = ["".join(t.text or "" for t in p.findall(f".//{A}t")).strip() for p in el.findall(f".//{A}p")]
                    paras = [x for x in paras if x]
                    if nm == "PH_正文":
                        body_bullet_count += len(paras)
                    max_para_len = 65 if is_art_mode else 25
                    for para in paras:
                        if len(para) > max_para_len:
                            issues["V17"].append(f"P{pnum:02d} {nm}: para len {len(para)} > {max_para_len}: '{para}'")

                for m in re.finditer(r"([▲▼]?)([+−]\d+(?:\.\d+)?%?)", txt):
                    if not m.group(1):
                        issues["V20"].append(f"P{pnum:02d} {nm}: delta '{m.group(2)}' missing ▲/▼")

            if is_art_mode and not all_slide_texts:
                issues["V11"].append(f"P{pnum:02d}: no native editable text runs found (possible flattened slide)")

            if l1_count > 1:
                issues["V16"].append(f"P{pnum:02d}: {l1_count} L1 elements (>1)")
            if body_bullet_count > 5:
                issues["V17"].append(f"P{pnum:02d}: {body_bullet_count} body bullets (>5)")

            if require_disclaimer and not has_disclaimer:
                issues["V21"].append(f"P{pnum:02d}: missing required disclaimer")
            elif not require_disclaimer and has_disclaimer:
                issues["V21"].append(f"P{pnum:02d}: unexpected residual disclaimer text")

            if not any(k in lname for k in ("封面", "封底")):
                if not has_brow:
                    issues["V21"].append(f"P{pnum:02d}: missing PH_眉标")
                if not (is_art_mode and lname.startswith("A")) and not has_header_line:
                    issues["V21"].append(f"P{pnum:02d}: missing header line")
                if not has_slidenum:
                    issues["V21"].append(f"P{pnum:02d}: missing slide number")

            gframes = sroot.findall(f".//{P}spTree/{P}graphicFrame")
            if gframes:
                def _bbox_emu(el):
                    xf = el.find(f"{P}xfrm")
                    if xf is None:
                        xf = el.find(f".//{A}xfrm")
                    if xf is None:
                        return None
                    off, ext = xf.find(f"{A}off"), xf.find(f"{A}ext")
                    if off is None or ext is None:
                        return None
                    x, y = int(off.get("x", 0)), int(off.get("y", 0))
                    cx, cy = int(ext.get("cx", 0)), int(ext.get("cy", 0))
                    return (x, y, x + cx, y + cy) if cx > 0 and cy > 0 else None

                gf_bboxes = [b for b in (_bbox_emu(gf) for gf in gframes) if b is not None]
                for sp in sroot.findall(f".//{P}spTree/{P}sp"):
                    ph = sp.find(f".//{P}ph")
                    if ph is None:
                        continue
                    ph_type = ph.get("type")
                    if ph_type in ("sldNum", "dt", "ftr", "hdr"):
                        continue
                    has_text = any((t.text or "").strip() for t in sp.findall(f".//{A}t"))
                    if has_text:
                        continue
                    sp_name = get_shape_name(sp)
                    sp_box = _bbox_emu(sp)
                    overlaps_gf = bool(
                        sp_box and any(
                            sp_box[0] < gb[2] and gb[0] < sp_box[2] and sp_box[1] < gb[3] and gb[1] < sp_box[3]
                            for gb in gf_bboxes
                        )
                    )
                    if ph_type in ("chart", "tbl", None) or sp_name.startswith(("PH_图表", "PH_表格")) or overlaps_gf:
                        issues["V12"].append(
                            f"P{pnum:02d}: blocking unused placeholder '{sp_name}' (type={ph_type}, overlap={overlaps_gf}) overlaps native chart/table"
                        )

            for gf in sroot.findall(f".//{P}graphicFrame"):
                if gf.find(f".//{C}chart") is not None:
                    chart_count_slides += 1
                tbl = gf.find(f".//{A}tbl")
                if tbl is not None:
                    table_count_slides += 1
                    trs = tbl.findall(f"{A}tr")
                    gridCols = tbl.findall(f".//{A}gridCol")
                    if len(trs) > 7:
                        issues["V13"].append(f"P{pnum:02d}: table has {len(trs)} rows (>7)")
                    if len(gridCols) > 5:
                        issues["V13"].append(f"P{pnum:02d}: table has {len(gridCols)} cols (>5)")
                    for r_i, tr in enumerate(trs):
                        rh = int(tr.get("h", 0)) / EMU_PER_IN
                        if rh < 0.59:
                            issues["V13"].append(f"P{pnum:02d}: table row {r_i} height {rh:.2f}in < 0.60in")
                    for tc in tbl.findall(f".//{A}tc"):
                        t_txt = "".join(t.text or "" for t in tc.findall(f".//{A}t"))
                        for m in re.finditer(r"([▲▼]?)([+−]\d+(?:\.\d+)?%?)", t_txt):
                            if not m.group(1):
                                issues["V20"].append(f"P{pnum:02d} table: delta '{m.group(2)}' missing ▲/▼")
                        for b in BANNED_BRANDS:
                            if b in t_txt:
                                issues["V25"].append(f"P{pnum:02d} table: real brand '{b}'")

            if accent2_els > 3:
                issues["V19"].append(f"P{pnum:02d}: {accent2_els} accent2 elements (>3)")

        if chart_count_slides != len(chart_files) or len(embed_files) < len(chart_files):
            issues["V12"].append(f"Charts={chart_count_slides}, xmls={len(chart_files)}, embeds={len(embed_files)}")
        for cf in chart_files:
            croot = etree.fromstring(z.read(cf))
            chart = croot.find(f"{C}chart")
            if chart.find(f"{C}title") is not None:
                issues["V22"].append(f"{cf}: internal chart <c:title> present")
            for area_name, node in [("chartSpace", croot), ("plotArea", chart.find(f"{C}plotArea"))]:
                spPr = node.find(f"{C}spPr")
                if spPr is None or spPr.find(f"{A}noFill") is None or spPr.find(f"{A}ln/{A}noFill") is None:
                    issues["V22"].append(f"{cf}: {area_name} missing noFill/noLine")
            pa = chart.find(f"{C}plotArea")
            for ca in pa.findall(f"{C}catAx"):
                if ca.find(f"{C}majorGridlines") is not None:
                    issues["V22"].append(f"{cf}: vertical/category gridlines present")
            for bc in pa.findall(f"{C}barChart"):
                if len(bc.findall(f"{C}ser")) > 3:
                    issues["V22"].append(f"{cf}: barChart > 3 series")
            for lc in pa.findall(f"{C}lineChart"):
                if len(lc.findall(f"{C}ser")) > 3:
                    issues["V22"].append(f"{cf}: lineChart > 3 series")
            for dc in pa.findall(f"{C}doughnutChart"):
                if len(dc.findall(f".//{C}pt")) // 2 > 4:
                    issues["V22"].append(f"{cf}: doughnutChart > 4 sectors")
            for dl in croot.findall(f".//{C}dLbl"):
                tags = [el.tag.split("}")[-1] for el in dl]
                if tags and tags[0] != "idx":
                    issues["V22"].append(f"{cf}: <c:dLbl> child order invalid ({tags[0]} before idx), breaks PowerPoint/WPS chart editing")

    # Rendered PNG checks: V08 & V19
    pngs = sorted(glob.glob(os.path.join(preview_dir, "slide-*.png")),
                  key=lambda p: int(re.search(r"slide-(\d+)", os.path.basename(p)).group(1)))
    if len(pngs) != len(slide_meta):
        issues["V08"].append(f"Expected {len(slide_meta)} PNGs in {preview_dir}, found {len(pngs)}")
    else:
        acc2_rgb = hex_to_rgb(theme_colors["accent2"])
        a2_r, a2_g, a2_b = acc2_rgb
        total_pixels = 0
        total_acc2_pixels = 0
        ws_report = []
        for idx, pth in enumerate(pngs):
            pnum, bg_hex, is_cover_sec_end = slide_meta[idx]
            target_bg = hex_to_rgb(bg_hex)
            tb_r, tb_g, tb_b = target_bg
            im = Image.open(pth).convert("RGB")
            if im.size != (1920, 1080):
                issues["V08"].append(f"P{pnum:02d}: PNG size {im.size[0]}x{im.size[1]} != 1920x1080")
            im_s = im.resize((960, 540), Image.Resampling.NEAREST)
            pix = im_s.get_flattened_data() if hasattr(im_s, "get_flattened_data") else im_s.getdata()
            n_pix = len(pix)
            total_pixels += n_pix
            bg_cnt = 0
            a2_cnt = 0
            for r, g, b in pix:
                if abs(r - tb_r) <= 12 and abs(g - tb_g) <= 12 and abs(b - tb_b) <= 12:
                    if delta_e((r, g, b), target_bg) <= 3.0:
                        bg_cnt += 1
                elif abs(r - a2_r) <= 35 and abs(g - a2_g) <= 35 and abs(b - a2_b) <= 35:
                    if delta_e((r, g, b), acc2_rgb) <= 12.0:
                        a2_cnt += 1
            ws_pct = bg_cnt / n_pix * 100.0
            a2_pct = a2_cnt / n_pix * 100.0
            total_acc2_pixels += a2_cnt
            req_ws = 55.0 if is_cover_sec_end else 30.0
            ws_report.append((pnum, ws_pct, req_ws, a2_pct))
            if not is_art_mode and ws_pct < req_ws:
                issues["V08"].append(f"P{pnum:02d}: whitespace {ws_pct:.1f}% < {req_ws:.0f}%")

        deck_acc2_pct = total_acc2_pixels / total_pixels * 100.0
        max_acc2 = 12.0 if is_art_mode else 2.0
        if deck_acc2_pct > max_acc2:
            issues["V19"].append(f"Deck-wide accent2 pixel share {deck_acc2_pct:.3f}% > {max_acc2:.1f}%")
        print("\n--- Rendered Pixel Metrics (1920x1080) ---")
        for pnum, ws, req, a2 in ws_report:
            note = " (info: textured art mode)" if is_art_mode else f" (min {req:2.0f}%)"
            print(f"  P{pnum:02d}: whitespace={ws:5.1f}%{note} | accent2={a2:5.3f}%")
        print(f"  Deck-wide accent2 pixel share: {deck_acc2_pct:.3f}% (max {max_acc2:.1f}%)")

    print("\n=== V01–V25 Structural & Pixel Verification Summary ===")
    print(f"Mode: {deck_mode} | Slides: {len(slide_meta)} | Charts: {chart_count_slides} | Tables: {table_count_slides} | Media: {len(media_files)} | Min explicit font: {min_sz_found/100:.1f}pt")
    failed = 0
    for i in range(1, 26):
        code = f"V{i:02d}"
        if code in ("V14", "V15", "V23", "V24"):
            print(f"  {code}: [VERIFY VIA VISUAL INSPECTION / test_theme_swap.py]")
            continue
        ok = len(issues[code]) == 0
        if not ok:
            failed += 1
        print(f"  {code}: {'PASS' if ok else f'FAIL ({len(issues[code])} issue(s))'}")
        for msg in issues[code][:8]:
            print(f"       - {msg}")
    sys.exit(0 if failed == 0 else 1)


def main():
    parser = argparse.ArgumentParser(description="Generic V01-V25 verifier for commercial-pptx-studio.")
    parser.add_argument("pptx_path")
    parser.add_argument("preview_dir")
    parser.add_argument("--require-disclaimer", action="store_true", help="Require bottom-right disclaimer on all slides")
    parser.add_argument("--expected-layouts-json", help="Optional JSON list of expected layout names per slide")
    parser.add_argument("--allow-roundrect", action="store_true", help="Allow roundRect for Bento/Brutalist styles")
    parser.add_argument("--deck-mode", choices=["data_report", "visual_art", "hybrid"], default="data_report", help="Verification track")
    args = parser.parse_args()
    exp = json.load(open(args.expected_layouts_json, encoding="utf-8")) if args.expected_layouts_json else None
    verify(args.pptx_path, args.preview_dir, args.require_disclaimer, exp, args.allow_roundrect, args.deck_mode)


if __name__ == "__main__":
    main()
