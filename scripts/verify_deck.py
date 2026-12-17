#!/usr/bin/env python3
"""
Generic Automated Binary Verification (V01–V26) for commercial-pptx-studio.
Supports ANY slide count, ANY theme palette (read dynamically from theme1.xml),
grammar-aware visual rules (--grammar swiss|bento|gallery, orthogonal to --deck-mode),
optional disclaimer check (--require-disclaimer, default False), and lossless 960x540 getcolors() PNG metrics.

Usage:
  python verify_deck.py <pptx_path> [preview_dir] [--stage early|final] \
    [--grammar swiss|bento|gallery] [--deck-mode data_report|visual_art|hybrid] \
    [--require-disclaimer] [--require-notes] [--expected-layouts-json layouts.json] [--json out.json]
"""

import argparse
import glob
import io
import json
import math
import os
import posixpath
import re
import sys
import zipfile
from collections import defaultdict
from lxml import etree
from PIL import Image

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
A = f"{{{A_NS}}}"
C = f"{{{C_NS}}}"
P = f"{{{P_NS}}}"
R = f"{{{R_NS}}}"
P159 = f"{{{P159_NS}}}"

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


def _oklch_hue_diff_deg(hex1, hex2):
    """Minimal OKLCH hue separation in degrees [0, 180] (neutral C < 0.03 returns 180)."""
    def _to_oklch(hx):
        r, g, b = hex_to_rgb(hx)
        def lin(c):
            c /= 255.0
            return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4
        rl, gl, bl = lin(r), lin(g), lin(b)
        l = 0.4122214708 * rl + 0.5363325363 * gl + 0.0514459929 * bl
        m = 0.2119034982 * rl + 0.6806995451 * gl + 0.1073969566 * bl
        s = 0.0883024619 * rl + 0.2817188376 * gl + 0.6299787005 * bl
        l_ = math.copysign(abs(l) ** (1.0 / 3.0), l)
        m_ = math.copysign(abs(m) ** (1.0 / 3.0), m)
        s_ = math.copysign(abs(s) ** (1.0 / 3.0), s)
        a_v = 1.9779984951 * l_ - 2.4285922050 * m_ + 0.4505937099 * s_
        b_v = 0.0259040371 * l_ + 0.7827717662 * m_ - 0.8086757660 * s_
        return math.hypot(a_v, b_v), math.atan2(b_v, a_v)
    c1, h1 = _to_oklch(hex1)
    c2, h2 = _to_oklch(hex2)
    if c1 < 0.03 or c2 < 0.03:
        return 180.0
    diff = abs(math.degrees(h1 - h2)) % 360.0
    return round(min(diff, 360.0 - diff), 1)


def _scan_zh_punctuation_issues(txt):
    """Detect ASCII stand-in punctuation inside Chinese prose (better-typography discipline)."""
    if not txt or not re.search(r"[\u4e00-\u9fff]", txt):
        return []
    found = []
    # Skip URLs / code-like CLI flags (--flag)
    cleaned = re.sub(r"https?://\S+", "", txt)
    if re.search(r"(?<![A-Za-z0-9\-])--(?![A-Za-z0-9\-])", cleaned):
        found.append("'--' (use '——')")
    if re.search(r"(?<!\.)\.\.\.(?!\.)", cleaned):
        found.append("'...' (use '……')")
    if re.search(r'"[^"\n]*[\u4e00-\u9fff][^"\n]*"', cleaned):
        found.append('straight quotes "..." (use “” or 「」)')
    return found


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


def resolve_shape_bbox_in(sp, lroot):
    """Return (x, y, w, h) in inches, falling back to matching layout placeholder bbox when omitted on slide."""
    bb = get_bbox_in(sp)
    if bb is not None and bb[2] > 0 and bb[3] > 0:
        return bb
    ph = sp.find(f".//{P}ph")
    if ph is not None and lroot is not None:
        ph_idx = ph.get("idx")
        ph_type = ph.get("type")
        for lsp in lroot.findall(f".//{P}spTree/{P}sp"):
            lph = lsp.find(f".//{P}ph")
            if lph is None:
                continue
            if (ph_idx is not None and lph.get("idx") == ph_idx) or (
                ph_idx is None and ph_type is not None and lph.get("type") == ph_type
            ):
                lbb = get_bbox_in(lsp)
                if lbb is not None and lbb[2] > 0 and lbb[3] > 0:
                    return lbb
    return None


def _resolve_placeholder_default_sz(sp, lroot):
    ph = sp.find(f".//{P}ph")
    if ph is not None and lroot is not None:
        ph_idx = ph.get("idx")
        for lsp in lroot.findall(f".//{P}spTree/{P}sp"):
            lph = lsp.find(f".//{P}ph")
            if lph is not None and lph.get("idx") == ph_idx:
                dpr = lsp.find(f".//{A}defRPr")
                if dpr is None:
                    dpr = lsp.find(f".//{A}rPr")
                if dpr is not None and dpr.get("sz"):
                    return int(dpr.get("sz")) / 100.0
    return 14.0


def _char_advance_pt(ch, sz_pt, bold=False):
    cp = ord(ch)
    if (
        0x2E80 <= cp <= 0x9FFF
        or 0xF900 <= cp <= 0xFAFF
        or 0xFF00 <= cp <= 0xFFEF
        or ch in "《》【】（）·—…“”‘’、，。；：！？"
    ):
        return sz_pt * (1.03 if bold else 1.00)
    if ch.isspace():
        return sz_pt * 0.30
    if ch.isupper() or ch.isdigit():
        return sz_pt * (0.64 if bold else 0.58)
    return sz_pt * (0.54 if bold else 0.48)


def check_slide_v14(sroot, lroot, pnum, issues):
    """Automated V14 pre-check: (1) sibling text-box collision; (2) CJK/ASCII text overflow estimation."""
    text_boxes = []
    for sp in sroot.findall(f".//{P}spTree/{P}sp"):
        txBody = sp.find(f"{P}txBody")
        if txBody is None:
            continue
        full_txt = "".join(t.text or "" for t in txBody.findall(f".//{A}t")).strip()
        if not full_txt:
            continue
        nm = get_shape_name(sp)
        ph = sp.find(f".//{P}ph")
        ph_type = ph.get("type") if ph is not None else None
        if ph_type in ("sldNum", "dt", "ftr", "hdr"):
            continue
        bb = resolve_shape_bbox_in(sp, lroot)
        if bb is None:
            continue
        text_boxes.append((nm, bb, sp, txBody, full_txt))

        # --- (1) Text Overflow Estimation ---
        x, y, w, h = bb
        bpr = txBody.find(f"{A}bodyPr")
        # Skip vertically rotated axis labels (e.g., vert="vert270" / rot)
        if bpr is not None and (bpr.get("vert") not in (None, "horz") or bpr.get("rot")):
            continue
        l_ins = int(bpr.get("lIns", "91440")) / EMU_PER_IN if (bpr is not None and bpr.get("lIns") is not None) else 0.08
        r_ins = int(bpr.get("rIns", "91440")) / EMU_PER_IN if (bpr is not None and bpr.get("rIns") is not None) else 0.08
        t_ins = int(bpr.get("tIns", "45720")) / EMU_PER_IN if (bpr is not None and bpr.get("tIns") is not None) else 0.04
        b_ins = int(bpr.get("bIns", "45720")) / EMU_PER_IN if (bpr is not None and bpr.get("bIns") is not None) else 0.04

        uw_pt = max(14.0, (w - l_ins - r_ins) * 72.0)
        uh_pt = max(12.0, (h - t_ins - b_ins) * 72.0)
        default_sz = _resolve_placeholder_default_sz(sp, lroot)

        est_h_pt = 0.0
        for p_el in txBody.findall(f"{A}p"):
            runs = p_el.findall(f"{A}r")
            p_txt = "".join(t.text or "" for t in p_el.findall(f".//{A}t"))
            if not p_txt.strip():
                continue
            p_max_sz = 0.0
            p_adv_pt = 0.0
            for r in runs:
                rpr = r.find(f"{A}rPr")
                sz_pt = int(rpr.get("sz")) / 100.0 if (rpr is not None and rpr.get("sz")) else default_sz
                bold = (rpr.get("b") == "1") if rpr is not None else False
                spc_pt = int(rpr.get("spc")) / 100.0 if (rpr is not None and rpr.get("spc")) else 0.0
                p_max_sz = max(p_max_sz, sz_pt)
                t_el = r.find(f"{A}t")
                rt = (t_el.text or "") if t_el is not None else ""
                for ch in rt:
                    p_adv_pt += _char_advance_pt(ch, sz_pt, bold=bold) + max(0.0, spc_pt)
            if p_max_sz <= 0.0:
                p_max_sz = default_sz
                p_adv_pt = sum(_char_advance_pt(ch, p_max_sz) for ch in p_txt)

            # Determine line spacing multiplier
            line_mult = 1.18
            ppr = p_el.find(f"{A}pPr")
            if ppr is not None:
                spc_pct = ppr.find(f"{A}lnSpc/{A}spcPct")
                if spc_pct is not None and spc_pct.get("val"):
                    try:
                        line_mult = max(1.0, min(2.2, int(spc_pct.get("val")) / 100000.0))
                    except ValueError:
                        pass
            n_lines = max(1, math.ceil(p_adv_pt / (uw_pt * 1.06)))
            est_h_pt += n_lines * p_max_sz * line_mult

        # Flag genuine vertical overflow (> 1.24x available height, and > 10pt excess to avoid 1-line KPI false alarms)
        if est_h_pt > uh_pt * 1.24 and (est_h_pt - uh_pt) > 10.0:
            issues["V14"].append(
                f"P{pnum:02d} {nm}: estimated text height {est_h_pt:.0f}pt exceeds box {uh_pt:.0f}pt (likely overflow: '{full_txt[:22]}')"
            )

        # Compute effective ink vertical span (avoids false positives on empty bottom padding of 2-line title placeholders)
        ink_h = min(h, max(0.24, est_h_pt / 72.0 + t_ins + b_ins + 0.06))
        anchor = bpr.get("anchor", "t") if bpr is not None else "t"
        if anchor == "b":
            ink_y = y + (h - ink_h)
        elif anchor == "ctr":
            ink_y = y + (h - ink_h) / 2.0
        else:
            ink_y = y
        text_boxes[-1] = (nm, (x, ink_y, w, ink_h), sp, txBody, full_txt)

    # --- (2) Pairwise Text-Box Geometric Collision ---
    for i in range(len(text_boxes)):
        nm1, b1, _, _, t1 = text_boxes[i]
        if nm1 == "FIX_环形中心数字":
            continue
        x1, y1, w1, h1 = b1
        a1 = max(1e-6, w1 * h1)
        for j in range(i + 1, len(text_boxes)):
            nm2, b2, _, _, t2 = text_boxes[j]
            if nm2 == "FIX_环形中心数字":
                continue
            x2, y2, w2, h2 = b2
            ox = min(x1 + w1, x2 + w2) - max(x1, x2)
            oy = min(y1 + h1, y2 + h2) - max(y1, y2)
            if ox > 0.08 and oy > 0.08:
                inter_area = ox * oy
                min_area = min(a1, max(1e-6, w2 * h2))
                if inter_area / min_area >= 0.12:
                    issues["V14"].append(
                        f"P{pnum:02d}: textbox collision '{nm1}' vs '{nm2}' (overlap {ox:.2f}x{oy:.2f}in)"
                    )


GRAMMAR_LINE_WIDTHS = {
    "swiss": {6350, 9525},                                         # 0.5pt, 0.75pt
    "bento": {6350, 9525, 12700},                                  # 0.5pt, 0.75pt, 1.0pt
    "pastel": {6350, 9525, 12700, 19050},                          # 0.5pt, 0.75pt, 1.0pt, 1.5pt
    "brutalist": {6350, 9525, 12700, 19050, 25400, 31750},         # 0.5pt, 0.75pt, 1.0pt, 1.5pt, 2.0pt, 2.5pt
    "hud": {6350, 9525, 12700, 19050},                             # 0.5pt, 0.75pt, 1.0pt, 1.5pt
    "gallery": {6350, 7620, 9525, 12700, 19050, 25400, 31750},     # 0.5pt - 2.5pt
}

STYLES_REGISTRY_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "registry", "styles.json")


def _lookup_style_grammar(style_id):
    if not style_id or not os.path.exists(STYLES_REGISTRY_PATH):
        return None
    try:
        reg = json.load(open(STYLES_REGISTRY_PATH, encoding="utf-8"))
        st = reg.get("styles", {}).get(style_id)
        if st:
            return st.get("verify_grammar")
    except (OSError, json.JSONDecodeError):
        return None
    return None


def resolve_grammar(grammar, deck_mode, allow_roundrect=False, style_id=None):
    """Resolve effective visual grammar orthogonally to content deck_mode.

    Precedence:
      1. Explicit --grammar always wins for visual geometry/line-width/roundRect/header rules.
      2. --style-id lookup from registry/styles.json when --grammar is omitted.
      3. Deprecated --allow-roundrect maps to 'bento' when both are omitted.
      4. Otherwise default from --deck-mode ('gallery' for visual_art/hybrid, 'swiss' for data_report).
    """
    if grammar:
        return grammar
    if style_id:
        looked_up = _lookup_style_grammar(style_id)
        if looked_up:
            return looked_up
    if allow_roundrect:
        print(
            "[DEPRECATED] --allow-roundrect is superseded by --grammar bento; please migrate callers.",
            file=sys.stderr,
        )
        return "bento"
    return "gallery" if deck_mode in ("visual_art", "hybrid") else "swiss"


def verify(
    pptx_path,
    preview_dir=None,
    require_disclaimer=False,
    expected_layouts=None,
    allow_roundrect=False,
    deck_mode="data_report",
    stage="final",
    require_notes=False,
    json_out=None,
    grammar=None,
    style_id=None,
    allow_images=False,
):
    issues = defaultdict(list)
    is_art_mode = deck_mode in ("visual_art", "hybrid")
    eff_grammar = resolve_grammar(grammar, deck_mode, allow_roundrect=allow_roundrect, style_id=style_id)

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
            "Maple Mono CN", "Mona Sans", "Departure Mono",
            "+mj-lt", "+mj-ea", "+mj-cs", "+mn-lt", "+mn-ea", "+mn-cs",
            "思源宋体 CN", "思源黑体 CN",
        }
        banned_weights = ("Light", "Medium", "SemiBold", "Heavy", "ExtraLight", "Thin", "Black")
        min_sz_found = 999999
        sticker_verified_count = 0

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

            allowed_w = (
                {6350, 9525, 19050, 28575}
                if is_chart
                else GRAMMAR_LINE_WIDTHS.get(eff_grammar, GRAMMAR_LINE_WIDTHS["swiss"])
            )
            diag_icon_w = {6350, 7620, 9525, 11430, 12700, 15875, 19050}
            for ln in root.findall(f".//{A}ln"):
                if ln.find(f"{A}noFill") is not None:
                    continue
                w = ln.get("w")
                if w is not None:
                    w_int = int(w)
                    # Determine owning shape name for DIAG_ / ICON_ allowance
                    anc = ln.getparent()
                    owner_nm = ""
                    while anc is not None:
                        if etree.QName(anc).localname in ("sp", "cxnSp"):
                            owner_nm = get_shape_name(anc)
                            break
                        anc = anc.getparent()
                    eff_allowed = diag_icon_w if owner_nm.startswith(("DIAG_", "ICON_")) else allowed_w
                    if w_int not in eff_allowed:
                        issues["V09"].append(f"{xf}: line width {w_int/EMU_PER_PT:.2f}pt (w={w}) not allowed for grammar={eff_grammar} ({owner_nm or 'shape'})")

            for bad in ("innerShdw", "glow", "reflection", "scene3d", "sp3d"):
                found = root.findall(f".//{A}{bad}")
                if found:
                    issues["V10"].append(f"{xf}: banned effect <a:{bad}> ({len(found)})")
            # V10 Whitelist: ONLY keynote_bento & soft_pastel allow 100% schemeClr linear micro-gradients
            # and <= 8% opacity soft ambient outer shadows; all other grammars strictly ban gradFill & outerShdw.
            for gf in root.findall(f".//{A}gradFill"):
                if eff_grammar not in ("bento", "pastel"):
                    issues["V10"].append(f"{xf}: banned effect <a:gradFill> (grammar={eff_grammar})")
                else:
                    if gf.find(f"{A}path") is not None:
                        issues["V10"].append(f"{xf}: non-linear <a:gradFill>/<a:path> banned even on {eff_grammar}")
                    gs_list = gf.findall(f".//{A}gs")
                    if len(gs_list) < 2 or len(gs_list) > 3:
                        issues["V10"].append(f"{xf}: {eff_grammar} <a:gradFill> must have 2-3 stops (found {len(gs_list)})")
                    for gs in gs_list:
                        if gs.find(f"{A}schemeClr") is None or gs.find(f"{A}srgbClr") is not None:
                            issues["V10"].append(f"{xf}: {eff_grammar} <a:gradFill> stop must use 100% <a:schemeClr>")
            for sh in root.findall(f".//{A}outerShdw"):
                if eff_grammar not in ("bento", "pastel"):
                    issues["V10"].append(f"{xf}: banned effect <a:outerShdw> (grammar={eff_grammar})")
                else:
                    sc = sh.find(f"{A}schemeClr")
                    if sc is None or sh.find(f"{A}srgbClr") is not None:
                        issues["V10"].append(f"{xf}: {eff_grammar} <a:outerShdw> must use <a:schemeClr>")
                    else:
                        alp = sc.find(f"{A}alpha")
                        if alp is None:
                            issues["V10"].append(f"{xf}: {eff_grammar} <a:outerShdw> missing explicit <a:alpha> (<=8000)")
                        else:
                            try:
                                a_val = int(alp.get("val", "100000"))
                            except ValueError:
                                a_val = 100000
                            if a_val > 8000:
                                issues["V10"].append(f"{xf}: {eff_grammar} <a:outerShdw> alpha={a_val/1000:.1f}% > 8.0% max")
            if is_chart:
                for bad3d in ("bar3DChart", "line3DChart", "pie3DChart", "view3D"):
                    if root.findall(f".//{C}{bad3d}"):
                        issues["V10"].append(f"{xf}: 3D chart element <c:{bad3d}>")

            if eff_grammar not in ("bento", "pastel", "brutalist", "gallery"):
                for prst in root.findall(f".//{A}prstGeom"):
                    if prst.get("prst") == "roundRect":
                        issues["V11"].append(f"{xf}: roundRect shape found (not allowed for grammar={eff_grammar})")
            if not is_art_mode and not allow_images:
                pics = root.findall(f".//{P}pic")
                if pics:
                    xf_lname = layout_info.get(slide_to_layout.get(xf, ""), {}).get("name", "")
                    is_l20_slide = "L20_图文并排" in xf_lname
                    has_native_txt = any(t.text and t.text.strip() for t in root.findall(f".//{A}t"))
                    rels_map = {}
                    rels_path = posixpath.join(posixpath.dirname(xf), "_rels", posixpath.basename(xf) + ".rels")
                    if rels_path in names:
                        rroot = etree.fromstring(z.read(rels_path))
                        for rel in rroot:
                            rid = rel.get("Id")
                            tgt = rel.get("Target")
                            if rid and tgt:
                                rels_map[rid] = posixpath.normpath(posixpath.join(posixpath.dirname(xf), tgt))
                    non_sticker_count = 0
                    for pic in pics:
                        cnv = pic.find(f".//{P}cNvPr")
                        pnm = cnv.get("name", "") if cnv is not None else ""
                        bb = get_bbox_in(pic)
                        area_ratio = (bb[2] * bb[3]) / (13.333 * 7.5) if bb else 1.0
                        is_whitelisted_sticker = (
                            (pnm.startswith("IMG_可爱贴纸") or pnm.startswith("FLUENT_STICKER_"))
                            and area_ratio <= 0.22
                            and has_native_txt
                        )
                        if is_whitelisted_sticker:
                            blip = pic.find(f".//{A}blip")
                            rid = blip.get(f"{R}embed") if blip is not None else None
                            media_target = rels_map.get(rid) if rid else None
                            has_real_alpha = False
                            alpha_err = None
                            if not media_target or media_target not in names:
                                alpha_err = f"unresolved media target ({rid})"
                            else:
                                try:
                                    with Image.open(io.BytesIO(z.read(media_target))) as sim:
                                        if sim.mode in ("RGBA", "LA") or (sim.mode == "P" and "transparency" in sim.info):
                                            a_min, _a_max = sim.convert("RGBA").getchannel("A").getextrema()
                                            has_real_alpha = a_min < 255
                                except Exception as ex:
                                    alpha_err = str(ex)
                            if not has_real_alpha:
                                reason = alpha_err or "opaque background (no transparent pixels alpha < 255)"
                                issues["V11"].append(
                                    f"{xf}: sticker '{pnm}' ({media_target or 'unknown'}) failed PNG transparency check: {reason}"
                                )
                            else:
                                sticker_verified_count += 1
                        else:
                            non_sticker_count += 1
                            if not is_l20_slide:
                                issues["V11"].append(f"{xf}: non-sticker image <p:pic> '{pnm}' found (area={area_ratio:.1%}; only allowed on L20_图文并排展示 or with --allow-images)")
                    if is_l20_slide and non_sticker_count > 1:
                        issues["V11"].append(f"{xf}: L20_图文并排展示 allows at most 1 non-sticker <p:pic> (found {non_sticker_count})")

        if not is_art_mode and not allow_images and media_files:
            # Allow embedded media ONLY if every <p:pic> across slides passed the whitelisted sticker or L20 check above
            has_any_pic = False
            for sf in slide_files:
                if etree.fromstring(z.read(sf)).findall(f".//{P}pic"):
                    has_any_pic = True
                    break
            if not has_any_pic:
                issues["V11"].append(f"Embedded orphan media files found: {media_files}")

        allowed_theme_fonts = {
            "Source Han Serif CN",
            "Source Han Sans CN",
            "Maple Mono CN",
            "Mona Sans",
            "Departure Mono",
        }
        for tag in ("majorFont", "minorFont"):
            fnode = theme_root.find(f".//{A}fontScheme/{A}{tag}")
            for sub in ("latin", "ea"):
                el = fnode.find(f"{A}{sub}")
                tf = el.get("typeface", "") if el is not None else ""
                if tf not in allowed_theme_fonts:
                    issues["V03"].append(f"theme1.xml {tag}/{sub}='{tf}'")
            for fscript in fnode.findall(f"{A}font"):
                if fscript.get("script") in ("Hans", "Hant"):
                    tf = fscript.get("typeface", "")
                    if tf not in allowed_theme_fonts:
                        issues["V03"].append(f"theme1.xml {tag}/font[{fscript.get('script')}]='{tf}'")

        chart_count_slides = 0
        table_count_slides = 0
        notes_count_slides = 0
        animated_count_slides = 0
        max_auto_stagger_ms = 0
        transition_kinds = defaultdict(int)
        advisories = {
            "color_hue_separation": [],
            "typography_punctuation": [],
            "motion_pacing": [],
        }
        slide_meta = []

        # T0 color advisory (better-colors): check OKLCH 15deg separation between accent2 and semantic status colors
        if all(k in theme_colors for k in ("accent2", "accent5", "accent6")):
            d_acc5 = _oklch_hue_diff_deg(theme_colors["accent2"], theme_colors["accent5"])
            d_acc6 = _oklch_hue_diff_deg(theme_colors["accent2"], theme_colors["accent6"])
            if d_acc5 < 15.0:
                advisories["color_hue_separation"].append(
                    f"accent2({theme_colors['accent2']}) vs accent5({theme_colors['accent5']}) OKLCH hue diff={d_acc5}deg < 15deg; rely on ▲+ sign (V20), never color alone"
                )
            if d_acc6 < 15.0:
                advisories["color_hue_separation"].append(
                    f"accent2({theme_colors['accent2']}) vs accent6({theme_colors['accent6']}) OKLCH hue diff={d_acc6}deg < 15deg; rely on ▼− sign (V20), never color alone"
                )

        for idx, sf in enumerate(slide_files):
            pnum = idx + 1
            sroot = etree.fromstring(z.read(sf))
            lf = slide_to_layout.get(sf)
            linfo = layout_info[lf]
            lname = linfo["name"]
            lroot = linfo["root"]
            bg_slot = linfo["bg_slot"]
            bg_hex = theme_colors.get(bg_slot, theme_colors["lt1"])
            is_cover_sec_end = any(k in lname for k in ("封面", "章节", "封底", "金句"))
            slide_meta.append((pnum, bg_hex, is_cover_sec_end))

            # Inspect Speaker Notes & Transitions
            rel_path = sf.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            has_notes_txt = False
            if rel_path in names:
                rroot_n = etree.fromstring(z.read(rel_path))
                for rel in rroot_n:
                    if "notesSlide" in (rel.get("Type") or ""):
                        ntarget = rel.get("Target", "").replace("../", "ppt/")
                        if ntarget in names:
                            nroot = etree.fromstring(z.read(ntarget))
                            body_chunks = []
                            for nsp in nroot.findall(f".//{P}spTree/{P}sp"):
                                nph = nsp.find(f".//{P}ph")
                                ph_type = nph.get("type", "") if nph is not None else ""
                                if ph_type == "sldNum":
                                    continue
                                txt_chunk = "".join(t.text or "" for t in nsp.findall(f".//{A}t")).strip()
                                if txt_chunk:
                                    body_chunks.append(txt_chunk)
                            if body_chunks:
                                has_notes_txt = True
                                for nchunk in body_chunks:
                                    for p_hit in _scan_zh_punctuation_issues(nchunk):
                                        advisories["typography_punctuation"].append(f"P{pnum:02d} Notes: {p_hit}")
            if has_notes_txt:
                notes_count_slides += 1
            elif require_notes:
                issues["V26"].append(f"P{pnum:02d}: missing native Speaker Notes")

            # Inspect slide animations & stagger cap (animation-principles: auto total stagger <= 750ms)
            timing_el = sroot.find(f"{P}timing")
            if timing_el is not None:
                animated_count_slides += 1
                auto_delays = []
                for ctn in timing_el.findall(f".//{P}cTn"):
                    if ctn.get("presetClass") == "entr" and ctn.get("nodeType") in ("afterEffect", "withEffect"):
                        st_cond = ctn.find(f"{P}stCondLst/{P}cond")
                        if st_cond is not None and (st_cond.get("delay") or "").isdigit():
                            auto_delays.append(int(st_cond.get("delay")))
                if auto_delays:
                    slide_max_delay = max(auto_delays)
                    if slide_max_delay > max_auto_stagger_ms:
                        max_auto_stagger_ms = slide_max_delay
                    if slide_max_delay > 750:
                        advisories["motion_pacing"].append(
                            f"P{pnum:02d}: auto entrance stagger span {slide_max_delay}ms > 750ms (recommended <= 700ms cap)"
                        )

            if sroot.find(f".//{P159}morph") is not None:
                transition_kinds["morph"] += 1
            elif sroot.find(f".//{P}transition/{P}fade") is not None:
                transition_kinds["fade"] += 1
            elif sroot.find(f".//{P}transition/{P}push") is not None:
                transition_kinds["push"] += 1
            elif sroot.find(f".//{P}transition") is not None:
                transition_kinds["other"] += 1

            if expected_layouts and idx < len(expected_layouts) and lname != expected_layouts[idx]:
                issues["V05"].append(f"P{pnum:02d}: layout '{lname}' != '{expected_layouts[idx]}'")
            elif not lname or lname == "DEFAULT":
                issues["V05"].append(f"P{pnum:02d}: unnamed/DEFAULT layout '{lname}'")

            fix_boxes = []
            for sp in sroot.findall(f".//{P}spTree/{P}sp"):
                if not is_placeholder(sp) and sp.find(f".//{P}txBody") is not None:
                    nm = get_shape_name(sp)
                    if nm.startswith(("DIAG_", "MOD_")):
                        continue
                    if not nm.startswith("FIX_"):
                        issues["V05"].append(f"P{pnum:02d}: non-PH textbox '{nm}' does not start with FIX_, DIAG_, or MOD_")
                    else:
                        fix_boxes.append(nm)
            if len(fix_boxes) > 4:
                issues["V05"].append(f"P{pnum:02d}: {len(fix_boxes)} FIX_ boxes (> 4)")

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
                    if src_label == "slide" and not nm.startswith(("ICON_", "DIAG_")):
                        if any(sc.get("val") == "accent2" for sc in el.findall(f".//{A}schemeClr")):
                            accent2_els += 1

                    if bb is not None and (src_label == "slide" or not is_placeholder(el)):
                        x, y, w, h = bb
                        x2, y2 = round(x + w, 3), round(y + h, 3)
                        is_footer = y >= 6.85
                        is_bleed_deco = nm.startswith("DECO_构成") or nm.startswith("ART_")
                        if eff_grammar == "gallery":
                            if not is_bleed_deco:
                                if x < 0.45 or x2 > 12.88:
                                    issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: x=[{x},{x2}] outside gallery safe zone")
                                if y < 0.45 or y2 > 7.30:
                                    issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: y=[{y},{y2}] outside gallery safe zone")
                        elif eff_grammar in ("bento", "pastel", "brutalist", "hud"):
                            if not is_bleed_deco:
                                if x < 0.40 or x2 > 12.95:
                                    issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: x=[{x},{x2}] outside {eff_grammar} safe zone [0.40,12.95]")
                                if is_footer:
                                    if y < 6.85 or y2 > 7.32:
                                        issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: {eff_grammar} footer y=[{y},{y2}] outside [6.85,7.32]")
                                else:
                                    if y < 0.36 or y2 > 6.80:
                                        issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: {eff_grammar} body y=[{y},{y2}] outside [0.36,6.80]")
                        else:
                            # swiss grammar: strict 12-column grid + Swiss margins
                            if x < 0.647 or x2 > 12.687:
                                issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: x=[{x},{x2}] outside [0.667,12.667]")
                            if y >= 6.88:
                                if y < 6.88 or y2 > 7.25:
                                    issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: footer y=[{y},{y2}] outside [6.90,7.225]")
                            else:
                                if y < 0.58 or y2 > 6.62:
                                    issues["V07"].append(f"P{pnum:02d} ({src_label}) {nm}: body y=[{y},{y2}] outside [0.60,6.60]")

                            is_short_bar = nm.startswith("DECO_") and "短块" in nm
                            is_dot = nm.startswith("DECO_节点_")
                            is_gutter_line = nm in ("DECO_双图竖线", "DECO_矩阵竖线")
                            is_diag_or_icon = nm.startswith(("DIAG_", "ICON_"))
                            if is_diag_or_icon or is_gutter_line:
                                pass
                            elif is_short_bar or is_dot:
                                if not near_grid(x):
                                    issues["V06"].append(f"P{pnum:02d} {nm}: left x={x} not on grid")
                            elif w == 0:
                                if not near_grid(x):
                                    issues["V06"].append(f"P{pnum:02d} {nm}: vertical line x={x} not on grid")
                            else:
                                if not near_grid(x) or not near_grid(x2):
                                    issues["V06"].append(f"P{pnum:02d} ({src_label}) {nm}: x=[{x},{x2}] not on grid")

            # Collect opaque filled containers from BOTH layout (behind) and slide (front) for accurate card-level WCAG contrast (V18)
            filled_containers = []
            for container_tree in (lroot, sroot):
                for sp_c in container_tree.findall(f".//{P}spTree/{P}sp"):
                    if container_tree is lroot and is_placeholder(sp_c):
                        continue
                    sf_el = sp_c.find(f"{P}spPr/{A}solidFill/{A}schemeClr")
                    if sf_el is None:
                        sf_el = sp_c.find(f"{P}spPr/{A}gradFill/{A}gsLst/{A}gs/{A}schemeClr")
                    if sf_el is not None:
                        alpha_el = sf_el.find(f"{A}alpha")
                        if alpha_el is not None and int(alpha_el.get("val", "100000")) < 50000:
                            continue
                        c_bb = get_bbox_in(sp_c)
                        c_hex = theme_colors.get(sf_el.get("val"))
                        if c_bb and c_hex:
                            filled_containers.append((sp_c, c_bb, c_hex))

            def _effective_bg_hex(el):
                own_sf = el.find(f"{P}spPr/{A}solidFill/{A}schemeClr")
                if own_sf is not None and own_sf.get("val") in theme_colors:
                    return theme_colors[own_sf.get("val")]
                eb = get_bbox_in(el)
                if eb:
                    cx, cy = eb[0] + eb[2] / 2.0, eb[1] + eb[3] / 2.0
                    # Top-most (last drawn) enclosing filled container (excluding self)
                    for sp_c, c_bb, c_hex in reversed(filled_containers):
                        if sp_c is el:
                            continue
                        if c_bb[0] <= cx <= c_bb[0] + c_bb[2] and c_bb[1] <= cy <= c_bb[1] + c_bb[3]:
                            return c_hex
                return bg_hex

            body_bullet_count = 0
            for nm, txt, el in all_slide_texts:
                for p_hit in _scan_zh_punctuation_issues(txt):
                    advisories["typography_punctuation"].append(f"P{pnum:02d} {nm}: {p_hit}")
                for b in BANNED_BRANDS:
                    if b in txt:
                        issues["V25"].append(f"P{pnum:02d} {nm}: real brand '{b}' found")

                has_l1_in_shape = False
                inherited_sz_pt = None
                inherited_sc = None
                if is_placeholder(el):
                    ph = el.find(f".//{P}ph")
                    ph_idx = ph.get("idx")
                    for lsp in lroot.findall(f".//{P}spTree/{P}sp"):
                        lph = lsp.find(f".//{P}ph")
                        if lph is not None and lph.get("idx") == ph_idx:
                            dpr = lsp.find(f".//{A}defRPr")
                            if dpr is None:
                                dpr = lsp.find(f".//{A}rPr")
                            if dpr is not None:
                                if dpr.get("sz"):
                                    inherited_sz_pt = int(dpr.get("sz")) / 100.0
                                inherited_sc = dpr.find(f"{A}solidFill/{A}schemeClr")
                            break
                for r in el.findall(f".//{A}r"):
                    rpr = r.find(f"{A}rPr")
                    sz_str = rpr.get("sz") if rpr is not None else None
                    sz_pt = int(sz_str) / 100.0 if sz_str else inherited_sz_pt
                    if sz_pt is not None and sz_pt >= 96.0:
                        has_l1_in_shape = True
                    sc = rpr.find(f"{A}solidFill/{A}schemeClr") if rpr is not None else None
                    if sc is None:
                        sc = inherited_sc
                    if sc is not None:
                        cslot = sc.get("val")
                        if eff_grammar == "swiss" and cslot == "accent2" and sz_pt is not None and sz_pt < 24.0:
                            issues["V18"].append(f"P{pnum:02d} {nm}: accent2 text at {sz_pt}pt < 24pt")
                        chex = theme_colors.get(cslot)
                        if chex:
                            eff_bg = _effective_bg_hex(el)
                            cr = contrast_ratio(chex, eff_bg)
                            req = 3.0 if (sz_pt is not None and sz_pt >= 24.0) else 4.5
                            if cr < req:
                                issues["V18"].append(f"P{pnum:02d} {nm}: contrast {cslot}({chex}) on {eff_bg} = {cr:.2f} < {req}")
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

                for m in re.finditer(r"([▲▼]\s*)?(?<![A-Za-z\u4e00-\u9fff])([+−]\d+(?:\.\d+)?%?)", txt):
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

            if not any(k in lname for k in ("封面", "封底", "金句")):
                if not has_brow:
                    issues["V21"].append(f"P{pnum:02d}: missing PH_眉标")
                if eff_grammar == "swiss" and not has_header_line:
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

            # Check for ANY empty unfilled text placeholders on the slide (hidden in LibreOffice PDF
            # but rendered as dashed prompt boxes in PowerPoint/WPS and skipped by entrance animations).
            for sp in sroot.findall(f".//{P}spTree/{P}sp"):
                ph = sp.find(f".//{P}ph")
                if ph is None:
                    continue
                ph_type = ph.get("type")
                if ph_type in ("sldNum", "dt", "ftr", "hdr", "chart", "tbl"):
                    continue
                sp_name = get_shape_name(sp)
                if sp_name.startswith(("PH_图表", "PH_表格")):
                    continue
                has_text = any((t.text or "").strip() for t in sp.findall(f".//{A}t"))
                if not has_text:
                    issues["V12"].append(
                        f"P{pnum:02d}: empty unfilled placeholder '{sp_name}' (shows dashed prompt box in PowerPoint/WPS and skipped by animations)"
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
                        for m in re.finditer(r"([▲▼]\s*)?(?<![A-Za-z\u4e00-\u9fff])([+−]\d+(?:\.\d+)?%?)", t_txt):
                            if not m.group(1):
                                issues["V20"].append(f"P{pnum:02d} table: delta '{m.group(2)}' missing ▲/▼")
                        for b in BANNED_BRANDS:
                            if b in t_txt:
                                issues["V25"].append(f"P{pnum:02d} table: real brand '{b}'")

            if accent2_els > 3:
                issues["V19"].append(f"P{pnum:02d}: {accent2_els} accent2 elements (>3)")

            check_slide_v14(sroot, lroot, pnum, issues)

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
                grp_el = bc.find(f"{C}grouping")
                max_ser = 4 if (grp_el is not None and grp_el.get("val") == "percentStacked") else 3
                if len(bc.findall(f"{C}ser")) > max_ser:
                    issues["V22"].append(f"{cf}: barChart > {max_ser} series")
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

    # Rendered PNG checks: V08 & V19 (skipped when --stage early)
    ws_report = []
    deck_acc2_pct = None
    if stage == "final":
        pngs = sorted(glob.glob(os.path.join(preview_dir or "", "slide-*.png")),
                      key=lambda p: int(re.search(r"slide-(\d+)", os.path.basename(p)).group(1)))
        if len(pngs) != len(slide_meta):
            issues["V08"].append(f"Expected {len(slide_meta)} PNGs in {preview_dir}, found {len(pngs)}")
        else:
            acc2_rgb = hex_to_rgb(theme_colors["accent2"])
            a2_r, a2_g, a2_b = acc2_rgb
            lt2_rgb = hex_to_rgb(theme_colors.get("lt2", theme_colors["lt1"]))
            l2_r, l2_g, l2_b = lt2_rgb
            count_card_bg_as_ws = eff_grammar in ("bento", "pastel", "brutalist", "hud")
            total_pixels = 0
            total_acc2_pixels = 0
            for idx, pth in enumerate(pngs):
                pnum, bg_hex, is_cover_sec_end = slide_meta[idx]
                target_bg = hex_to_rgb(bg_hex)
                tb_r, tb_g, tb_b = target_bg
                im = Image.open(pth).convert("RGB")
                if im.size != (1920, 1080):
                    issues["V08"].append(f"P{pnum:02d}: PNG size {im.size[0]}x{im.size[1]} != 1920x1080")
                im_s = im.resize((960, 540), Image.Resampling.NEAREST)
                n_pix = im_s.width * im_s.height
                total_pixels += n_pix
                colors = im_s.getcolors(maxcolors=n_pix)
                if colors is None:
                    from collections import Counter
                    pix = im_s.get_flattened_data() if hasattr(im_s, "get_flattened_data") else im_s.getdata()
                    colors = [(cnt, rgb) for rgb, cnt in Counter(pix).items()]
                bg_cnt = 0
                a2_cnt = 0
                for cnt, (r, g, b) in colors:
                    if abs(r - tb_r) <= 12 and abs(g - tb_g) <= 12 and abs(b - tb_b) <= 12 and delta_e((r, g, b), target_bg) <= 3.0:
                        bg_cnt += cnt
                    elif count_card_bg_as_ws and abs(r - l2_r) <= 12 and abs(g - l2_g) <= 12 and abs(b - l2_b) <= 12 and delta_e((r, g, b), lt2_rgb) <= 3.0:
                        bg_cnt += cnt
                    elif abs(r - a2_r) <= 35 and abs(g - a2_g) <= 35 and abs(b - a2_b) <= 35 and delta_e((r, g, b), acc2_rgb) <= 12.0:
                        a2_cnt += cnt
                ws_pct = bg_cnt / n_pix * 100.0
                a2_pct = a2_cnt / n_pix * 100.0
                total_acc2_pixels += a2_cnt
                req_ws = 55.0 if is_cover_sec_end else 30.0
                ws_report.append((pnum, ws_pct, req_ws, a2_pct))
                if not is_art_mode and ws_pct < req_ws:
                    issues["V08"].append(f"P{pnum:02d}: whitespace {ws_pct:.1f}% < {req_ws:.0f}%")

            deck_acc2_pct = total_acc2_pixels / total_pixels * 100.0
            acc2_caps = {"brutalist": 10.0, "bento": 4.0, "pastel": 3.5, "hud": 3.0, "swiss": 2.0, "gallery": 12.0}
            max_acc2 = 12.0 if is_art_mode else acc2_caps.get(eff_grammar, 2.0)
            if deck_acc2_pct > max_acc2:
                issues["V19"].append(f"Deck-wide accent2 pixel share {deck_acc2_pct:.3f}% > {max_acc2:.1f}%")
            print("\n--- Rendered Pixel Metrics (1920x1080) ---")
            for pnum, ws, req, a2 in ws_report:
                note = " (info: textured art mode)" if is_art_mode else f" (min {req:2.0f}%)"
                print(f"  P{pnum:02d}: whitespace={ws:5.1f}%{note} | accent2={a2:5.3f}%")
            print(f"  Deck-wide accent2 pixel share: {deck_acc2_pct:.3f}% (max {max_acc2:.1f}%)")

    tr_summary = ", ".join(f"{k}:{v}" for k, v in sorted(transition_kinds.items())) if transition_kinds else "none"
    print(f"\n=== V01–V26 Structural & Pixel Verification Summary (stage={stage}) ===")
    print(
        f"Mode: {deck_mode} | Grammar: {eff_grammar} | Slides: {len(slide_meta)} | Charts: {chart_count_slides} | "
        f"Tables: {table_count_slides} | Notes: {notes_count_slides}/{len(slide_meta)} | "
        f"Transitions: {tr_summary} | Animated: {animated_count_slides}/{len(slide_meta)} (maxStagger={max_auto_stagger_ms}ms) | "
        f"Media: {len(media_files)} | Min explicit font: {min_sz_found/100:.1f}pt"
    )
    failed = 0
    max_v = 26 if require_notes else 25
    checks_json = {}
    pending_checks = []
    per_slide_issues = defaultdict(list)
    for i in range(1, max_v + 1):
        code = f"V{i:02d}"
        if code in ("V15", "V23", "V24"):
            print(f"  {code}: [VERIFY VIA VISUAL INSPECTION / test_theme_swap.py]")
            checks_json[code] = {"status": "MANUAL_OR_SWAP", "issues": []}
            pending_checks.append(code)
            continue
        if code == "V08" and stage == "early":
            print(f"  {code}: [SKIPPED in early stage — run --stage final after rendering 1920x1080 PNGs]")
            checks_json[code] = {"status": "SKIPPED", "issues": []}
            pending_checks.append(code)
            continue
        ok = len(issues[code]) == 0
        if not ok:
            failed += 1
        entry = {"status": "PASS" if ok else "FAIL", "issues": list(issues[code])}
        if code == "V11" and ok and sticker_verified_count > 0:
            entry["scope_note"] = (
                f"Checked sticker object name, area <= 22%, and PNG alpha transparency for {sticker_verified_count} sticker(s); "
                "absence of baked text must still be confirmed via V15 visual inspection."
            )
        if code == "V25":
            entry["scope_note"] = (
                "Limited text blacklist pre-check only; does NOT guarantee absence of unlisted brands, "
                "image logos, or data fictionality — manual compliance review still required."
            )
        checks_json[code] = entry
        for msg in issues[code]:
            m_slide = re.match(r"^(P\d{2})\b", msg)
            if m_slide:
                per_slide_issues[m_slide.group(1)].append(f"[{code}] {msg}")
            else:
                per_slide_issues["DECK"].append(f"[{code}] {msg}")
        extra_note = ""
        if code == "V14" and ok:
            extra_note = " (automated overflow/collision pre-check; still confirm visually on 1920x1080 PNG)"
        elif code == "V11" and ok and sticker_verified_count > 0:
            extra_note = (
                f" (verified name/area<=22%/PNG alpha transparency for {sticker_verified_count} sticker(s); "
                "confirm no baked text via V15 visual inspection)"
            )
        elif code == "V25" and ok:
            extra_note = " (limited text blacklist scan only; manual brand/logo/data compliance review still required)"
        print(f"  {code}: {'PASS' + extra_note if ok else f'FAIL ({len(issues[code])} issue(s))'}")
        for msg in issues[code][:8]:
            print(f"       - {msg}")

    adv_total = sum(len(v) for v in advisories.values())
    if adv_total > 0:
        print(f"\n--- T0 Design Advisories ({adv_total} item(s), non-blocking) ---")
        for k, items in advisories.items():
            for msg in items[:6]:
                print(f"  [{k}] {msg}")
            if len(items) > 6:
                print(f"  [{k}] ... and {len(items) - 6} more")

    auto_checks_passed = failed == 0
    all_gates_complete = auto_checks_passed and len(pending_checks) == 0
    if pending_checks:
        print(
            f"\nNote: auto_checks_passed={auto_checks_passed}, all_gates_complete={all_gates_complete} "
            f"(pending manual/skipped checks: {', '.join(pending_checks)})"
        )

    if json_out:
        report = {
            "passed": auto_checks_passed,
            "auto_checks_passed": auto_checks_passed,
            "all_gates_complete": all_gates_complete,
            "pending_checks": pending_checks,
            "failed_check_count": failed,
            "pptx_path": os.path.abspath(pptx_path),
            "preview_dir": os.path.abspath(preview_dir) if preview_dir else None,
            "stage": stage,
            "deck_mode": deck_mode,
            "grammar": eff_grammar,
            "require_notes": require_notes,
            "require_disclaimer": require_disclaimer,
            "summary": {
                "slide_count": len(slide_meta),
                "chart_count": chart_count_slides,
                "table_count": table_count_slides,
                "notes_count": notes_count_slides,
                "transitions": dict(transition_kinds),
                "animated_slides": animated_count_slides,
                "max_auto_stagger_ms": max_auto_stagger_ms,
                "media_count": len(media_files),
                "min_font_pt": round(min_sz_found / 100.0, 1) if min_sz_found < 999999 else None,
                "deck_accent2_pct": round(deck_acc2_pct, 3) if deck_acc2_pct is not None else None,
            },
            "checks": checks_json,
            "advisories": advisories,
            "per_slide_issues": dict(sorted(per_slide_issues.items())),
            "pixel_metrics": [
                {
                    "slide": f"P{pnum:02d}",
                    "whitespace_pct": round(ws, 1),
                    "min_whitespace_pct": round(req, 1),
                    "accent2_pct": round(a2, 3),
                }
                for pnum, ws, req, a2 in ws_report
            ],
        }
        os.makedirs(os.path.dirname(os.path.abspath(json_out)), exist_ok=True)
        with open(json_out, "w", encoding="utf-8") as jf:
            json.dump(report, jf, ensure_ascii=False, indent=2)
        print(f"Wrote structured validation JSON: {json_out}")

    sys.exit(0 if failed == 0 else 1)


def main():
    parser = argparse.ArgumentParser(description="Generic V01-V26 verifier for commercial-pptx-studio.")
    parser.add_argument("pptx_path")
    parser.add_argument("preview_dir", nargs="?", default=None, help="1920x1080 PNG directory (required in final stage)")
    parser.add_argument("--stage", choices=["early", "final"], default="final", help="early=XML-only fast gate; final=full XML+PNG gate")
    parser.add_argument("--require-disclaimer", action="store_true", help="Require bottom-right disclaimer on all slides")
    parser.add_argument("--require-notes", dest="require_notes", action="store_true", default=True, help="Require native Speaker Notes on every slide (V26, enabled by default)")
    parser.add_argument("--no-require-notes", dest="require_notes", action="store_false", help="Disable V26 native Speaker Notes check")
    parser.add_argument("--expected-layouts-json", help="Optional JSON list of expected layout names per slide")
    parser.add_argument(
        "--grammar",
        choices=["swiss", "bento", "pastel", "brutalist", "hud", "gallery"],
        default=None,
        help="Visual surface grammar controlling V06/V07/V09/V11/V18/V21 (overrides --style-id and --deck-mode visual defaults)",
    )
    parser.add_argument(
        "--style-id",
        dest="style_id",
        default=None,
        help="Optional style ID (e.g. S05, S08, S09, S07, A01) to auto-resolve --grammar from registry/styles.json",
    )
    parser.add_argument(
        "--allow-roundrect",
        action="store_true",
        help="[DEPRECATED] Alias for --grammar bento when --grammar is omitted",
    )
    parser.add_argument("--deck-mode", choices=["data_report", "visual_art", "hybrid"], default="data_report", help="Content & media track (orthogonal to --grammar)")
    parser.add_argument("--allow-images", action="store_true", help="Allow embedded <p:pic> images in commercial mode (L20_图文并排展示 is always allowed)")
    parser.add_argument("--json", dest="json_out", help="Optional path to write structured validation.json report")
    args = parser.parse_args()
    if args.stage == "final" and not args.preview_dir:
        parser.error("preview_dir is required when --stage final (use --stage early for pre-render structural checks)")
    exp = json.load(open(args.expected_layouts_json, encoding="utf-8")) if args.expected_layouts_json else None
    verify(
        args.pptx_path,
        args.preview_dir,
        args.require_disclaimer,
        exp,
        args.allow_roundrect,
        args.deck_mode,
        stage=args.stage,
        require_notes=args.require_notes,
        json_out=args.json_out,
        grammar=args.grammar,
        style_id=args.style_id,
        allow_images=args.allow_images,
    )


if __name__ == "__main__":
    main()
