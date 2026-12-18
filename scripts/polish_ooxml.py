#!/usr/bin/env python3
"""
Generic OOXML Theme Injector & Post-Processor for commercial-pptx-studio.
Ensures 100% compliance with V02, V03, V04, V09, V10, V22, V23, V24 for ANY style palette & font pair:
- Optional --theme <theme.json> injects 12-slot <a:clrScheme> & theme name in memory before polishing
  (eliminating the separate apply_theme.js Node/JSZip pass).
- Preserves all 5 fail-fast invariants before writing any output (theme.name, 12 6-hex slots,
  theme1.xml + clrScheme presence, raw XML 6-hex <a:srgbClr>, and legal <a:prstDash>), plus
  <c:crossesAt val="autoZero"/> repair and empty ZIP directory removal.
- Reads palette from the updated in-memory theme1.xml and converts ALL srgbClr outside theme1.xml
  into schemeClr (0 hardcoded RGB across slides, layouts, masters, notes, charts, tables).
- Writes majorFont/minorFont into theme1.xml (latin + ea + Hans + Hant; empty cs) and strips
  pitchFamily/charset from latin/ea/cs/buFont with lang="zh-CN".
- Propagates canonical semantic PH_* placeholder names, fixes DECO shapes, polishes native charts
  with strict OOXML XSD child ordering, and writes atomically via temp file + os.replace with
  try/finally cleanup.

Third-Party Attribution & Modification Notice:
  Theme injection, fail-fast srgbClr/prstDash validation, crossesAt repair, and empty ZIP directory
  stripping were ported and adapted from `anthropics/skills` (`skills/pptx` `apply_theme.js`,
  commit `6e83444f`, Apache License 2.0; full verbatim license preserved in
  `scripts/ooxml_engine/LICENSE.txt`).

Usage:
  python polish_ooxml.py <pptx_path> [chart_specs.json] \
    [--theme theme.json] [--out out.pptx] [--theme-only] \
    [--major-font "Source Han Serif CN"] [--minor-font "Source Han Sans CN"] \
    [--ph-map-json custom_ph_map.json] [--transition none|fade|morph|push] [--animate none|fade_in]
"""

import argparse
import json
import os
import re
import sys
import tempfile
import zipfile
from lxml import etree

THEME_SLOTS = (
    "dk1", "lt1", "dk2", "lt2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
)
VALID_DASHES = {
    "solid", "dot", "dash", "lgDash", "dashDot", "lgDashDot",
    "lgDashDotDot", "sysDash", "sysDot", "sysDashDot", "sysDashDotDot",
}
_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
_BAD_SRGB_RE = re.compile(r'<a:srgbClr\b[^>]*\bval="((?![0-9A-Fa-f]{6}")[^"]*)"')
_PRST_DASH_RE = re.compile(r'<a:prstDash\b[^>]*\bval="([^"]*)"')
_CTRL_CHAR_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

A = f"{{{A_NS}}}"
C = f"{{{C_NS}}}"
P = f"{{{P_NS}}}"
MC = f"{{{MC_NS}}}"
P14 = f"{{{P14_NS}}}"
P159 = f"{{{P159_NS}}}"

DEFAULT_LAYOUT_PH_ORDER = {
    "L01_封面": ["PH_眉标", "PH_标题", "PH_导语", "PH_正文"],
    "L02_目录": [
        "PH_眉标", "PH_标题", "PH_导语",
        "PH_目录序号_1", "PH_目录条目_1", "PH_目录页码_1",
        "PH_目录序号_2", "PH_目录条目_2", "PH_目录页码_2",
        "PH_目录序号_3", "PH_目录条目_3", "PH_目录页码_3",
        "PH_目录序号_4", "PH_目录条目_4", "PH_目录页码_4",
        "PH_目录序号_5", "PH_目录条目_5", "PH_目录页码_5",
    ],
    "L03_章节过渡": ["PH_眉标", "PH_KPI数字", "PH_标题", "PH_导语"],
    "L04_核心KPI看板": [
        "PH_眉标", "PH_标题", "PH_KPI标签", "PH_KPI数字", "PH_KPI同比", "PH_导语",
        "PH_KPI标签_1", "PH_KPI同比_1", "PH_KPI数字_1",
        "PH_KPI标签_2", "PH_KPI同比_2", "PH_KPI数字_2",
        "PH_KPI标签_3", "PH_KPI同比_3", "PH_KPI数字_3",
    ],
    "L05_单图解读": ["PH_眉标", "PH_标题", "PH_KPI数字", "PH_KPI标签", "PH_正文", "PH_图表"],
    "L06_双图对比": [
        "PH_眉标", "PH_标题",
        "PH_KPI标签_左", "PH_图表_左", "PH_正文_左",
        "PH_KPI标签_右", "PH_图表_右", "PH_正文_右",
    ],
    "L07_复盘归因矩阵": [
        "PH_眉标", "PH_标题",
        "PH_KPI标签_Q1", "PH_正文_Q1",
        "PH_KPI标签_Q2", "PH_正文_Q2",
        "PH_KPI标签_Q3", "PH_正文_Q3",
        "PH_KPI标签_Q4", "PH_正文_Q4",
    ],
    "L08_明年路线图": [
        "PH_眉标", "PH_标题",
        "PH_KPI标签_Q1", "PH_导语_Q1", "PH_正文_Q1",
        "PH_KPI标签_Q2", "PH_导语_Q2", "PH_正文_Q2",
        "PH_KPI标签_Q3", "PH_导语_Q3", "PH_正文_Q3",
        "PH_KPI标签_Q4", "PH_导语_Q4", "PH_正文_Q4",
    ],
    "L09_预算人手表格": ["PH_眉标", "PH_标题", "PH_KPI数字", "PH_KPI标签", "PH_正文", "PH_表格"],
    "L10_封底": ["PH_眉标", "PH_标题", "PH_导语", "PH_正文"],
    "L11_要点与引文": [
        "PH_眉标", "PH_标题", "PH_KPI数字", "PH_KPI标签",
        "PH_要点指标_1", "PH_要点正文_1",
        "PH_要点指标_2", "PH_要点正文_2",
        "PH_要点指标_3", "PH_要点正文_3",
        "PH_要点指标_4", "PH_要点正文_4",
        "PH_要点指标_5", "PH_要点正文_5",
    ],
    "L12_通栏趋势图": [
        "PH_眉标", "PH_标题", "PH_图表",
        "PH_要点标签_1", "PH_正文_1",
        "PH_要点标签_2", "PH_正文_2",
        "PH_要点标签_3", "PH_正文_3",
    ],
    "L13_逻辑图解": ["PH_眉标", "PH_标题", "PH_导语"],
    "L14_居中宣言封面": ["PH_眉标", "PH_标题", "PH_导语", "PH_正文"],
    "L15_上下分割封面": ["PH_眉标", "PH_标题", "PH_导语", "PH_正文"],
    "L16_横向卡片目录": [
        "PH_眉标", "PH_标题", "PH_导语",
        "PH_目录序号_1", "PH_目录条目_1", "PH_目录页码_1",
        "PH_目录序号_2", "PH_目录条目_2", "PH_目录页码_2",
        "PH_目录序号_3", "PH_目录条目_3", "PH_目录页码_3",
        "PH_目录序号_4", "PH_目录条目_4", "PH_目录页码_4",
    ],
    "L17_四等分KPI横排": [
        "PH_眉标", "PH_标题", "PH_导语",
        "PH_KPI标签_1", "PH_KPI数字_1", "PH_KPI同比_1",
        "PH_KPI标签_2", "PH_KPI数字_2", "PH_KPI同比_2",
        "PH_KPI标签_3", "PH_KPI数字_3", "PH_KPI同比_3",
        "PH_KPI标签_4", "PH_KPI数字_4", "PH_KPI同比_4",
    ],
    "L18_右文左图解读": ["PH_眉标", "PH_标题", "PH_KPI数字", "PH_KPI标签", "PH_正文"],
    "L19_三栏并列卡片": [
        "PH_眉标", "PH_标题",
        "PH_栏标_1", "PH_栏题_1", "PH_正文_1",
        "PH_栏标_2", "PH_栏题_2", "PH_正文_2",
        "PH_栏标_3", "PH_栏题_3", "PH_正文_3",
    ],
    "L20_图文并排展示": ["PH_眉标", "PH_标题", "PH_配图_主", "PH_KPI数字", "PH_KPI标签", "PH_正文"],
    "L21_极简金句冲击页": ["PH_眉标", "PH_标题", "PH_导语"],
    "A01_艺术封面": ["PH_眉标", "PH_标题", "PH_导语", "PH_正文"],
    "A02_画廊大图叙事": ["PH_配图_主", "PH_眉标", "PH_标题", "PH_正文", "PH_图注"],
    "A03_三联摄影拼贴": [
        "PH_眉标", "PH_标题", "PH_导语",
        "PH_配图_1", "PH_图题_1", "PH_图注_1",
        "PH_配图_2", "PH_图题_2", "PH_图注_2",
        "PH_配图_3", "PH_图题_3", "PH_图注_3",
    ],
    "A04_大留白宣言引文": ["PH_眉标", "PH_标题", "PH_正文"],
    "A05_非对称图文画册": ["PH_眉标", "PH_标题", "PH_正文", "PH_配图_主", "PH_图注"],
    "A06_艺术目录序言": [
        "PH_眉标", "PH_标题", "PH_导语",
        "PH_目录号_1", "PH_目录名_1",
        "PH_目录号_2", "PH_目录名_2",
        "PH_目录号_3", "PH_目录名_3",
        "PH_目录号_4", "PH_目录名_4",
    ],
    "A07_色块拼贴作品展": ["PH_配图_主", "PH_眉标", "PH_标题", "PH_导语", "PH_正文"],
    "A08_艺术封底": ["PH_眉标", "PH_标题", "PH_导语", "PH_正文"],
    "AL01_艺术封面": ["PH_眉标", "PH_标题", "PH_导语", "PH_正文"],
    "AL02_画廊大图叙事": ["PH_配图_主", "PH_眉标", "PH_标题", "PH_正文", "PH_图注"],
    "AL03_三联摄影拼贴": [
        "PH_眉标", "PH_标题", "PH_导语",
        "PH_配图_1", "PH_图题_1", "PH_图注_1",
        "PH_配图_2", "PH_图题_2", "PH_图注_2",
        "PH_配图_3", "PH_图题_3", "PH_图注_3",
    ],
    "AL04_大留白宣言引文": ["PH_眉标", "PH_标题", "PH_正文"],
    "AL05_非对称图文画册": ["PH_眉标", "PH_标题", "PH_正文", "PH_配图_主", "PH_图注"],
    "AL06_艺术目录序言": [
        "PH_眉标", "PH_标题", "PH_导语",
        "PH_目录号_1", "PH_目录名_1",
        "PH_目录号_2", "PH_目录名_2",
        "PH_目录号_3", "PH_目录名_3",
        "PH_目录号_4", "PH_目录名_4",
    ],
    "AL07_色块拼贴作品展": ["PH_配图_主", "PH_眉标", "PH_标题", "PH_导语", "PH_正文"],
    "AL08_艺术封底": ["PH_眉标", "PH_标题", "PH_导语", "PH_正文"],
}

AX_ORDER = [
    "axId", "scaling", "delete", "axPos", "majorGridlines", "minorGridlines",
    "title", "numFmt", "majorTickMark", "minorTickMark", "tickLblPos",
    "spPr", "txPr", "crossAx", "crosses", "crossesAt", "auto", "lblAlgn",
    "lblOffset", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl",
    "crossBetween", "majorUnit", "minorUnit", "dispUnits", "extLst",
]
DLBLS_ORDER = [
    "dLbl", "delete", "numFmt", "spPr", "txPr", "dLblPos", "showLegendKey",
    "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize",
    "separator", "showLeaderLines", "leaderLines", "extLst",
]
DLBL_ORDER = [
    "idx", "delete", "layout", "tx", "numFmt", "spPr", "txPr", "dLblPos",
    "showLegendKey", "showVal", "showCatName", "showSerName", "showPercent",
    "showBubbleSize", "separator", "extLst",
]
SER_BAR_ORDER = ["idx", "order", "tx", "spPr", "invertIfNegative", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "shape", "extLst"]
SER_LINE_ORDER = ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "smooth", "extLst"]
SER_PIE_ORDER = ["idx", "order", "tx", "spPr", "explosion", "dPt", "dLbls", "cat", "val", "extLst"]
SER_RADAR_ORDER = ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "cat", "val", "extLst"]
SER_SCATTER_ORDER = ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "trendline", "errBars", "xVal", "yVal", "smooth", "extLst"]
SER_BUBBLE_ORDER = ["idx", "order", "tx", "spPr", "invertIfNegative", "dPt", "dLbls", "trendline", "errBars", "xVal", "yVal", "bubbleSize", "bubble3D", "extLst"]
BAR_CHART_ORDER = ["barDir", "grouping", "varyColors", "ser", "dLbls", "gapWidth", "overlap", "serLines", "axId", "extLst"]
LEGEND_ORDER = ["legendPos", "legendEntry", "layout", "overlay", "spPr", "txPr", "extLst"]
SPPR_ORDER = [
    "xfrm", "custGeom", "prstGeom",
    "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill",
    "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst",
]


def extract_theme_slots(theme_bytes):
    """Extract {slot: HEX6} dictionary from theme1.xml."""
    slots = {}
    root = etree.fromstring(theme_bytes)
    clr = root.find(f".//{A}clrScheme")
    if clr is not None:
        for slot in THEME_SLOTS:
            node = clr.find(f"{A}{slot}")
            if node is not None:
                srgb = node.find(f"{A}srgbClr")
                if srgb is not None and srgb.get("val"):
                    slots[slot] = srgb.get("val").upper()
    return slots


def _hex_luminance(hx):
    hx = (hx or "FFFFFF").lstrip("#")
    r, g, b = (int(hx[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
    def lin(c):
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)


def _best_text_slot_on(bg_slot, theme_slots):
    """Pick 'lt1' or 'dk1' whichever gives higher WCAG contrast against bg_slot."""
    bg_lum = _hex_luminance(theme_slots.get(bg_slot, "1E3A5F"))
    l_lt1 = _hex_luminance(theme_slots.get("lt1", "FFFFFF"))
    l_dk1 = _hex_luminance(theme_slots.get("dk1", "111111"))
    cr_lt1 = (max(bg_lum, l_lt1) + 0.05) / (min(bg_lum, l_lt1) + 0.05)
    cr_dk1 = (max(bg_lum, l_dk1) + 0.05) / (min(bg_lum, l_dk1) + 0.05)
    return "lt1" if cr_lt1 >= cr_dk1 else "dk1"


def apply_bento_subtle_effects(sp, is_dark):
    """Upgrade a master DECO_BENTO_* card container to 100% schemeClr linear micro-gradient + <=8% ambient shadow."""
    spPr = sp.find(f"{P}spPr")
    if spPr is None:
        return
    # Only target substantial Bento card containers filled with lt2/bg2 (never small pills, bars, or accent lines)
    sf = spPr.find(f"{A}solidFill")
    if sf is None:
        return
    sc = sf.find(f"{A}schemeClr")
    if sc is None or sc.get("val") not in ("lt2", "bg2"):
        return
    slot_val = sc.get("val")
    ext = spPr.find(f"{A}xfrm/{A}ext")
    if ext is not None:
        cx = int(ext.get("cx", "0"))
        cy = int(ext.get("cy", "0"))
        if cx < 1800000 or cy < 900000:
            return

    spPr.remove(sf)
    for old_gf in list(spPr.findall(f"{A}gradFill")):
        spPr.remove(old_gf)

    gf = etree.Element(f"{A}gradFill", rotWithShape="1")
    gsLst = etree.SubElement(gf, f"{A}gsLst")
    gs0 = etree.SubElement(gsLst, f"{A}gs", pos="0")
    sc0 = etree.SubElement(gs0, f"{A}schemeClr", val=slot_val)
    if is_dark:
        etree.SubElement(sc0, f"{A}lumMod", val="107000")
        etree.SubElement(sc0, f"{A}lumOff", val="1200")
    else:
        etree.SubElement(sc0, f"{A}lumMod", val="101500")

    gs1 = etree.SubElement(gsLst, f"{A}gs", pos="100000")
    sc1 = etree.SubElement(gs1, f"{A}schemeClr", val=slot_val)
    etree.SubElement(sc1, f"{A}lumMod", val=("95000" if is_dark else "98000"))
    # Vertical 90-degree top-to-bottom sheen avoids diagonal 8-bit PDF banding on wide cards
    etree.SubElement(gf, f"{A}lin", ang="5400000", scaled="1")
    insert_ordered(spPr, gf, SPPR_ORDER)

    for old_ef in list(spPr.findall(f"{A}effectLst")):
        spPr.remove(old_ef)
    ef = etree.Element(f"{A}effectLst")
    sh = etree.SubElement(
        ef,
        f"{A}outerShdw",
        blurRad="177800",
        dist="50800",
        dir="5400000",
        algn="ctr",
        rotWithShape="0",
    )
    sh_sc = etree.SubElement(sh, f"{A}schemeClr", val=("bg1" if is_dark else "tx1"))
    etree.SubElement(sh_sc, f"{A}alpha", val=("8000" if is_dark else "6000"))
    insert_ordered(spPr, ef, SPPR_ORDER)


def build_hex_to_scheme(theme_bytes):
    """Build dynamic HEX -> schemeClr lookup from theme1.xml plus common defaults."""
    mapping = {
        "FFFFFF": "lt1",
        "F9F9F9": "lt1",
        "000000": "dk1",
        "888888": "accent4",
    }
    root = etree.fromstring(theme_bytes)
    clr = root.find(f".//{A}clrScheme")
    # Priority order: primary slots first, accent1 overrides dk2 when identical
    slot_order = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]
    for slot in slot_order:
        node = clr.find(f"{A}{slot}")
        if node is not None:
            srgb = node.find(f"{A}srgbClr")
            if srgb is not None and srgb.get("val"):
                mapping[srgb.get("val").upper()] = slot
    return mapping


def replace_srgb_with_scheme(root, hex_to_scheme, is_chart=False):
    for srgb in list(root.findall(f".//{A}srgbClr")):
        val = (srgb.get("val") or "").upper()
        slot = hex_to_scheme.get(val)
        if slot is None:
            slot = "accent4" if is_chart else "dk1"
        scheme = etree.Element(f"{A}schemeClr", val=slot)
        for child in list(srgb):
            scheme.append(child)
        parent = srgb.getparent()
        if parent is not None:
            parent.replace(srgb, scheme)


def dedup_paragraph_ppr(root):
    """Deduplicate <a:pPr> inside <a:p> (pptxgenjs 4.0.1 emits one per run in multi-run paragraphs)
    and enforce index-0 placement per OOXML CT_TextParagraph XSD."""
    for p in root.iter(f"{A}p"):
        pprs = [child for child in p if child.tag == f"{A}pPr"]
        if not pprs:
            continue
        primary = pprs[0]
        for extra in pprs[1:]:
            p.remove(extra)
        if p.index(primary) != 0:
            p.remove(primary)
            p.insert(0, primary)


def normalize_fonts_in_tree(root, major_font, minor_font):
    """Normalize fonts to theme slots (+mj/+mn), enforce >=12pt, strip pitchFamily/charset, and dedup <a:pPr>."""
    dedup_paragraph_ppr(root)
    for rpr in root.iter(f"{A}rPr", f"{A}defRPr", f"{A}endParaRPr"):
        if rpr.get("lang") == "en-US":
            rpr.set("lang", "zh-CN")
        sz = rpr.get("sz")
        if sz is not None:
            try:
                if int(sz) < 1200:
                    rpr.set("sz", "1200")
            except ValueError:
                pass
        latin = rpr.find(f"{A}latin")
        if latin is not None:
            for attr in ("pitchFamily", "charset"):
                latin.attrib.pop(attr, None)
            tf = latin.get("typeface") or ""
            if tf in ("Arial", "Calibri", minor_font):
                latin.set("typeface", "+mn-lt")
                tf = "+mn-lt"
            elif tf == major_font:
                latin.set("typeface", "+mj-lt")
                tf = "+mj-lt"
            if tf in ("+mj-lt", "+mn-lt"):
                is_maj = tf == "+mj-lt"
                ea_val = "+mj-ea" if is_maj else "+mn-ea"
                cs_val = "+mj-cs" if is_maj else "+mn-cs"
                ea = rpr.find(f"{A}ea")
                if ea is None:
                    ea = etree.Element(f"{A}ea", typeface=ea_val)
                    latin.addnext(ea)
                else:
                    ea.set("typeface", ea_val)
                    for attr in ("pitchFamily", "charset"):
                        ea.attrib.pop(attr, None)
                cs = rpr.find(f"{A}cs")
                if cs is not None:
                    cs.set("typeface", cs_val)
                    for attr in ("pitchFamily", "charset"):
                        cs.attrib.pop(attr, None)
        else:
            for sub_tag in ("ea", "cs"):
                sub_el = rpr.find(f"{A}{sub_tag}")
                if sub_el is not None:
                    for attr in ("pitchFamily", "charset"):
                        sub_el.attrib.pop(attr, None)

    for buf in root.findall(f".//{A}buFont"):
        if buf.get("typeface") in ("Arial", "Calibri"):
            buf.set("typeface", "+mn-lt")
        for attr in ("pitchFamily", "charset"):
            buf.attrib.pop(attr, None)


def make_txpr(sz=1200, bold=False, scheme_color="accent3", theme_slot="+mn"):
    txPr = etree.Element(f"{C}txPr")
    etree.SubElement(txPr, f"{A}bodyPr")
    etree.SubElement(txPr, f"{A}lstStyle")
    p = etree.SubElement(txPr, f"{A}p")
    pPr = etree.SubElement(p, f"{A}pPr")
    defRPr = etree.SubElement(pPr, f"{A}defRPr", sz=str(sz), b=("1" if bold else "0"), lang="zh-CN")
    sf = etree.SubElement(defRPr, f"{A}solidFill")
    etree.SubElement(sf, f"{A}schemeClr", val=scheme_color)
    etree.SubElement(defRPr, f"{A}latin", typeface=f"{theme_slot}-lt")
    etree.SubElement(defRPr, f"{A}ea", typeface=f"{theme_slot}-ea")
    etree.SubElement(p, f"{A}endParaRPr", lang="zh-CN")
    return txPr


def insert_ordered(parent, new_el, order_tags):
    tag_name = etree.QName(new_el).localname
    target_rank = order_tags.index(tag_name) if tag_name in order_tags else len(order_tags)
    for idx, child in enumerate(list(parent)):
        cname = etree.QName(child).localname
        crank = order_tags.index(cname) if cname in order_tags else len(order_tags)
        if crank > target_rank:
            parent.insert(idx, new_el)
            return
    parent.append(new_el)


def set_sppr_nofill_noline(parent, order_tags=None):
    spPr = parent.find(f"{C}spPr")
    if spPr is None:
        spPr = etree.Element(f"{C}spPr")
        if order_tags:
            insert_ordered(parent, spPr, order_tags)
        else:
            parent.append(spPr)
    else:
        spPr.clear()
    etree.SubElement(spPr, f"{A}noFill")
    ln = etree.SubElement(spPr, f"{A}ln")
    etree.SubElement(ln, f"{A}noFill")


def polish_chart_xml(xml_bytes, chart_spec, hex_to_scheme, major_font, minor_font, theme_slots=None):
    theme_slots = theme_slots or {}
    root = etree.fromstring(xml_bytes)

    rc = root.find(f"{C}roundedCorners")
    if rc is not None:
        rc.set("val", "0")
    set_sppr_nofill_noline(
        root,
        ["date1904", "lang", "roundedCorners", "style", "clrMapOvr", "pivotSource", "protection",
         "chart", "spPr", "txPr", "externalData", "printSettings", "userShapes", "extLst"],
    )

    chart = root.find(f"{C}chart")
    title = chart.find(f"{C}title")
    if title is not None:
        chart.remove(title)
    atd = chart.find(f"{C}autoTitleDeleted")
    if atd is None:
        chart.insert(0, etree.Element(f"{C}autoTitleDeleted", val="1"))
    else:
        atd.set("val", "1")

    plotArea = chart.find(f"{C}plotArea")
    set_sppr_nofill_noline(plotArea)

    kind = chart_spec.get("kind")
    if not kind:
        has_bar = plotArea.find(f"{C}barChart") is not None
        has_line = plotArea.find(f"{C}lineChart") is not None
        if has_bar and has_line:
            kind = "combo"
        elif has_bar:
            bc = plotArea.find(f"{C}barChart")
            grp = bc.find(f"{C}grouping")
            if grp is not None and grp.get("val") == "percentStacked":
                kind = "stacked_100"
            else:
                bdir = bc.find(f"{C}barDir")
                kind = "hbar" if (bdir is not None and bdir.get("val") == "bar") else "bar"

    is_hbar = kind in ("hbar", "stacked_100")
    for c_idx, catAx in enumerate(plotArea.findall(f"{C}catAx")):
        del_el = catAx.find(f"{C}delete")
        is_deleted = del_el is not None and del_el.get("val") == "1"
        for tag in ("majorTickMark", "minorTickMark"):
            el = catAx.find(f"{C}{tag}")
            if el is not None:
                el.set("val", "none")
        for g in catAx.findall(f"{C}majorGridlines"):
            catAx.remove(g)
        spPr = catAx.find(f"{C}spPr")
        if spPr is None:
            spPr = etree.Element(f"{C}spPr")
            insert_ordered(catAx, spPr, AX_ORDER)
        else:
            spPr.clear()
        if is_deleted:
            ln = etree.SubElement(spPr, f"{A}ln")
            etree.SubElement(ln, f"{A}noFill")
            if c_idx > 0:
                cr = catAx.find(f"{C}crosses")
                if cr is None:
                    insert_ordered(catAx, etree.Element(f"{C}crosses", val="max"), AX_ORDER)
                else:
                    cr.set("val", "max")
        else:
            ln = etree.SubElement(spPr, f"{A}ln", w="9525")  # 0.75pt
            sf = etree.SubElement(ln, f"{A}solidFill")
            etree.SubElement(sf, f"{A}schemeClr", val="dk1")
        old_tx = catAx.find(f"{C}txPr")
        if old_tx is not None:
            catAx.remove(old_tx)
        insert_ordered(catAx, make_txpr(1200, False, "accent3"), AX_ORDER)

    for v_idx, valAx in enumerate(plotArea.findall(f"{C}valAx")):
        ax_pos_el = valAx.find(f"{C}axPos")
        ax_pos = ax_pos_el.get("val") if ax_pos_el is not None else "l"
        is_xy_chart = kind in ("scatter", "bubble")
        is_secondary = (not is_xy_chart) and (v_idx > 0 or ax_pos == "r")
        for tag in ("majorTickMark", "minorTickMark"):
            el = valAx.find(f"{C}{tag}")
            if el is not None:
                el.set("val", "none")
        spPr = valAx.find(f"{C}spPr")
        if spPr is None:
            spPr = etree.Element(f"{C}spPr")
            insert_ordered(valAx, spPr, AX_ORDER)
        else:
            spPr.clear()
        if is_xy_chart and ax_pos == "b":
            ln = etree.SubElement(spPr, f"{A}ln", w="9525")  # 0.75pt dk1 X-axis baseline
            sf = etree.SubElement(ln, f"{A}solidFill")
            etree.SubElement(sf, f"{A}schemeClr", val="dk1")
        else:
            ln = etree.SubElement(spPr, f"{A}ln")
            etree.SubElement(ln, f"{A}noFill")

        show_x_grid = bool(chart_spec.get("x_gridlines", False))
        is_xy_x_axis = is_xy_chart and ax_pos == "b"
        for g in valAx.findall(f"{C}majorGridlines"):
            valAx.remove(g)
        if not is_hbar and not is_secondary and (not is_xy_x_axis or show_x_grid):
            mg = etree.Element(f"{C}majorGridlines")
            gsp = etree.SubElement(mg, f"{C}spPr")
            gln = etree.SubElement(gsp, f"{A}ln", w="6350")  # 0.5pt
            gsf = etree.SubElement(gln, f"{A}solidFill")
            etree.SubElement(gsf, f"{A}schemeClr", val="accent4")
            insert_ordered(valAx, mg, AX_ORDER)

        old_tx = valAx.find(f"{C}txPr")
        if old_tx is not None:
            valAx.remove(old_tx)
        val_txt_slot = chart_spec.get("secondary_axis_color", "accent2") if is_secondary else "accent3"
        insert_ordered(valAx, make_txpr(1200, False, val_txt_slot), AX_ORDER)

    legend = chart.find(f"{C}legend")
    if legend is not None:
        set_sppr_nofill_noline(legend, LEGEND_ORDER)
        old_tx = legend.find(f"{C}txPr")
        if old_tx is not None:
            legend.remove(old_tx)
        insert_ordered(legend, make_txpr(1200, False, "accent3"), LEGEND_ORDER)

    if kind in ("bar", "hbar"):
        barChart = plotArea.find(f"{C}barChart")
        if barChart is not None:
            gw = barChart.find(f"{C}gapWidth")
            if gw is None:
                insert_ordered(barChart, etree.Element(f"{C}gapWidth", val="80"), BAR_CHART_ORDER)
            else:
                gw.set("val", "80")

            series_colors = chart_spec.get("series_colors", ["accent1"])
            highlight_pts = chart_spec.get("highlight_pts", {})
            show_only_pts = chart_spec.get("show_only_pts")
            num_pts = chart_spec.get("num_pts", 0)

            for s_idx, ser in enumerate(barChart.findall(f"{C}ser")):
                spPr = ser.find(f"{C}spPr")
                if spPr is None:
                    spPr = etree.Element(f"{C}spPr")
                    insert_ordered(ser, spPr, SER_BAR_ORDER)
                else:
                    spPr.clear()
                sf = etree.SubElement(spPr, f"{A}solidFill")
                etree.SubElement(sf, f"{A}schemeClr", val=series_colors[min(s_idx, len(series_colors) - 1)])
                ln = etree.SubElement(spPr, f"{A}ln")
                etree.SubElement(ln, f"{A}noFill")

                for dp in list(ser.findall(f"{C}dPt")):
                    ser.remove(dp)
                s_key = str(s_idx)
                if s_key in highlight_pts:
                    for pt_i_str, pt_color in sorted(highlight_pts[s_key].items(), key=lambda x: int(x[0])):
                        dPt = etree.Element(f"{C}dPt")
                        etree.SubElement(dPt, f"{C}idx", val=str(pt_i_str))
                        dsp = etree.SubElement(dPt, f"{C}spPr")
                        dsf = etree.SubElement(dsp, f"{A}solidFill")
                        etree.SubElement(dsf, f"{A}schemeClr", val=pt_color)
                        dln = etree.SubElement(dsp, f"{A}ln")
                        etree.SubElement(dln, f"{A}noFill")
                        insert_ordered(ser, dPt, SER_BAR_ORDER)

                dLbls = ser.find(f"{C}dLbls")
                if dLbls is not None:
                    old_tx = dLbls.find(f"{C}txPr")
                    if old_tx is not None:
                        dLbls.remove(old_tx)
                    insert_ordered(dLbls, make_txpr(1200, True, "dk1"), DLBLS_ORDER)
                    if show_only_pts is not None:
                        keep = set(show_only_pts.get(s_key, []))
                        for pt_i in range(num_pts):
                            if pt_i not in keep:
                                dl = etree.Element(f"{C}dLbl")
                                etree.SubElement(dl, f"{C}idx", val=str(pt_i))
                                etree.SubElement(dl, f"{C}delete", val="1")
                                insert_ordered(dLbls, dl, DLBLS_ORDER)

    elif kind == "stacked_100":
        barChart = plotArea.find(f"{C}barChart")
        if barChart is not None:
            gw = barChart.find(f"{C}gapWidth")
            if gw is None:
                insert_ordered(barChart, etree.Element(f"{C}gapWidth", val="55"), BAR_CHART_ORDER)
            else:
                gw.set("val", "55")
            ov = barChart.find(f"{C}overlap")
            if ov is None:
                insert_ordered(barChart, etree.Element(f"{C}overlap", val="100"), BAR_CHART_ORDER)
            else:
                ov.set("val", "100")

            series_colors = chart_spec.get("series_colors", ["accent1", "accent2", "accent3", "accent4"])
            for s_idx, ser in enumerate(barChart.findall(f"{C}ser")):
                col_slot = series_colors[min(s_idx, len(series_colors) - 1)]
                spPr = ser.find(f"{C}spPr")
                if spPr is None:
                    spPr = etree.Element(f"{C}spPr")
                    insert_ordered(ser, spPr, SER_BAR_ORDER)
                else:
                    spPr.clear()
                sf = etree.SubElement(spPr, f"{A}solidFill")
                etree.SubElement(sf, f"{A}schemeClr", val=col_slot)
                ln = etree.SubElement(spPr, f"{A}ln", w="6350")
                lsf = etree.SubElement(ln, f"{A}solidFill")
                etree.SubElement(lsf, f"{A}schemeClr", val="lt1")

                dLbls = ser.find(f"{C}dLbls")
                if dLbls is not None:
                    old_tx = dLbls.find(f"{C}txPr")
                    if old_tx is not None:
                        dLbls.remove(old_tx)
                    lbl_slot = _best_text_slot_on(col_slot, theme_slots) if theme_slots else ("dk1" if col_slot == "accent4" else "lt1")
                    insert_ordered(dLbls, make_txpr(1200, True, lbl_slot), DLBLS_ORDER)

    elif kind == "combo":
        barChart = plotArea.find(f"{C}barChart")
        if barChart is not None:
            gw = barChart.find(f"{C}gapWidth")
            if gw is None:
                insert_ordered(barChart, etree.Element(f"{C}gapWidth", val="75"), BAR_CHART_ORDER)
            else:
                gw.set("val", "75")
            bar_colors = chart_spec.get("bar_colors", ["accent1", "accent3"])
            bar_lbl_pos = chart_spec.get("bar_label_pos", "inBase")
            highlight_pts = chart_spec.get("highlight_pts", {})
            for s_idx, ser in enumerate(barChart.findall(f"{C}ser")):
                bcol = bar_colors[min(s_idx, len(bar_colors) - 1)]
                spPr = ser.find(f"{C}spPr")
                if spPr is None:
                    spPr = etree.Element(f"{C}spPr")
                    insert_ordered(ser, spPr, SER_BAR_ORDER)
                else:
                    spPr.clear()
                sf = etree.SubElement(spPr, f"{A}solidFill")
                etree.SubElement(sf, f"{A}schemeClr", val=bcol)
                ln = etree.SubElement(spPr, f"{A}ln")
                etree.SubElement(ln, f"{A}noFill")
                s_key = str(s_idx)
                if s_key in highlight_pts:
                    for dp in list(ser.findall(f"{C}dPt")):
                        ser.remove(dp)
                    for pt_i_str, pt_color in sorted(highlight_pts[s_key].items(), key=lambda x: int(x[0])):
                        dPt = etree.Element(f"{C}dPt")
                        etree.SubElement(dPt, f"{C}idx", val=str(pt_i_str))
                        dsp = etree.SubElement(dPt, f"{C}spPr")
                        dsf = etree.SubElement(dsp, f"{A}solidFill")
                        etree.SubElement(dsf, f"{A}schemeClr", val=pt_color)
                        dln = etree.SubElement(dsp, f"{A}ln")
                        etree.SubElement(dln, f"{A}noFill")
                        insert_ordered(ser, dPt, SER_BAR_ORDER)
                dLbls = ser.find(f"{C}dLbls")
                if dLbls is not None:
                    dp_el = dLbls.find(f"{C}dLblPos")
                    if dp_el is None:
                        insert_ordered(dLbls, etree.Element(f"{C}dLblPos", val=bar_lbl_pos), DLBLS_ORDER)
                    else:
                        dp_el.set("val", bar_lbl_pos)
                    old_tx = dLbls.find(f"{C}txPr")
                    if old_tx is not None:
                        dLbls.remove(old_tx)
                    bar_txt_slot = (
                        _best_text_slot_on(bcol, theme_slots)
                        if (bar_lbl_pos in ("inBase", "ctr", "inEnd") and theme_slots)
                        else "dk1"
                    )
                    insert_ordered(dLbls, make_txpr(1200, True, bar_txt_slot), DLBLS_ORDER)

        lineChart = plotArea.find(f"{C}lineChart")
        if lineChart is not None:
            line_colors = chart_spec.get("line_colors", ["accent2", "accent5"])
            line_lbl_pos = chart_spec.get("line_label_pos", "t")
            for s_idx, ser in enumerate(lineChart.findall(f"{C}ser")):
                lcol = line_colors[min(s_idx, len(line_colors) - 1)]
                spPr = ser.find(f"{C}spPr")
                if spPr is None:
                    spPr = etree.Element(f"{C}spPr")
                    insert_ordered(ser, spPr, SER_LINE_ORDER)
                else:
                    spPr.clear()
                ln = etree.SubElement(spPr, f"{A}ln", w="28575")  # 2.25pt
                sf = etree.SubElement(ln, f"{A}solidFill")
                etree.SubElement(sf, f"{A}schemeClr", val=lcol)

                m = ser.find(f"{C}marker")
                if m is None:
                    m = etree.Element(f"{C}marker")
                    insert_ordered(ser, m, SER_LINE_ORDER)
                else:
                    m.clear()
                etree.SubElement(m, f"{C}symbol", val="circle")
                etree.SubElement(m, f"{C}size", val="7")
                msp = etree.SubElement(m, f"{C}spPr")
                msf = etree.SubElement(msp, f"{A}solidFill")
                etree.SubElement(msf, f"{A}schemeClr", val=lcol)
                mln = etree.SubElement(msp, f"{A}ln", w="6350")
                mlsf = etree.SubElement(mln, f"{A}solidFill")
                etree.SubElement(mlsf, f"{A}schemeClr", val="lt1")

                dLbls = ser.find(f"{C}dLbls")
                if dLbls is not None:
                    dp_el = dLbls.find(f"{C}dLblPos")
                    if dp_el is None:
                        insert_ordered(dLbls, etree.Element(f"{C}dLblPos", val=line_lbl_pos), DLBLS_ORDER)
                    else:
                        dp_el.set("val", line_lbl_pos)
                    old_tx = dLbls.find(f"{C}txPr")
                    if old_tx is not None:
                        dLbls.remove(old_tx)
                    insert_ordered(dLbls, make_txpr(1200, True, lcol), DLBLS_ORDER)

                sm = ser.find(f"{C}smooth")
                if sm is None:
                    insert_ordered(ser, etree.Element(f"{C}smooth", val="0"), SER_LINE_ORDER)
                else:
                    sm.set("val", "0")

    elif kind == "line":
        lineChart = plotArea.find(f"{C}lineChart")
        if lineChart is not None:
            raw_key_pts = chart_spec.get("key_pts")
            key_pts = set(raw_key_pts) if raw_key_pts is not None else None
            raw_peak_pts = chart_spec.get("peak_pts")
            if raw_peak_pts is not None:
                peak_pts = set(raw_peak_pts)
            elif "peak_pt" in chart_spec and chart_spec["peak_pt"] is not None:
                peak_pts = {chart_spec["peak_pt"]}
            else:
                peak_pts = set()
            num_pts = chart_spec.get("num_pts", 12)
            end_below = chart_spec.get("end_label_below", False)
            line_colors = chart_spec.get("series_colors", ["accent1", "accent2", "accent5", "accent3"])
            for s_idx, ser in enumerate(lineChart.findall(f"{C}ser")):
                lcol = line_colors[min(s_idx, len(line_colors) - 1)]
                spPr = ser.find(f"{C}spPr")
                if spPr is None:
                    spPr = etree.Element(f"{C}spPr")
                    insert_ordered(ser, spPr, SER_LINE_ORDER)
                else:
                    spPr.clear()
                ln = etree.SubElement(spPr, f"{A}ln", w="28575")  # 2.25pt
                sf = etree.SubElement(ln, f"{A}solidFill")
                etree.SubElement(sf, f"{A}schemeClr", val=lcol)

                m = ser.find(f"{C}marker")
                if m is None:
                    m = etree.Element(f"{C}marker")
                    insert_ordered(ser, m, SER_LINE_ORDER)
                else:
                    m.clear()
                if key_pts is None:
                    etree.SubElement(m, f"{C}symbol", val="circle")
                    etree.SubElement(m, f"{C}size", val="6")
                    msp = etree.SubElement(m, f"{C}spPr")
                    msf = etree.SubElement(msp, f"{A}solidFill")
                    etree.SubElement(msf, f"{A}schemeClr", val=lcol)
                    mln = etree.SubElement(msp, f"{A}ln", w="6350")
                    mlsf = etree.SubElement(mln, f"{A}solidFill")
                    etree.SubElement(mlsf, f"{A}schemeClr", val="lt1")
                else:
                    etree.SubElement(m, f"{C}symbol", val="none")

                for dp in list(ser.findall(f"{C}dPt")):
                    ser.remove(dp)
                dpt_indices = sorted(key_pts) if key_pts is not None else sorted(peak_pts)
                for pt_i in dpt_indices:
                    dPt = etree.Element(f"{C}dPt")
                    etree.SubElement(dPt, f"{C}idx", val=str(pt_i))
                    dm = etree.SubElement(dPt, f"{C}marker")
                    etree.SubElement(dm, f"{C}symbol", val="circle")
                    is_peak = pt_i in peak_pts
                    etree.SubElement(dm, f"{C}size", val=("8" if is_peak else "7"))
                    dsp = etree.SubElement(dm, f"{C}spPr")
                    mcol = "accent2" if is_peak else lcol
                    dsf = etree.SubElement(dsp, f"{A}solidFill")
                    etree.SubElement(dsf, f"{A}schemeClr", val=mcol)
                    dln = etree.SubElement(dsp, f"{A}ln", w="6350")
                    dlsf = etree.SubElement(dln, f"{A}solidFill")
                    etree.SubElement(dlsf, f"{A}schemeClr", val=("lt1" if key_pts is None else mcol))
                    insert_ordered(ser, dPt, SER_LINE_ORDER)

                dLbls = ser.find(f"{C}dLbls")
                if dLbls is not None:
                    for old_dl in list(dLbls.findall(f"{C}dLbl")):
                        dLbls.remove(old_dl)
                    old_tx = dLbls.find(f"{C}txPr")
                    if old_tx is not None:
                        dLbls.remove(old_tx)
                    insert_ordered(dLbls, make_txpr(1200, True, "dk1"), DLBLS_ORDER)
                    if key_pts is not None:
                        for pt_i in range(num_pts):
                            if pt_i not in key_pts:
                                dl = etree.Element(f"{C}dLbl")
                                etree.SubElement(dl, f"{C}idx", val=str(pt_i))
                                etree.SubElement(dl, f"{C}delete", val="1")
                                insert_ordered(dLbls, dl, DLBLS_ORDER)
                            elif end_below and pt_i == num_pts - 1:
                                dl = etree.Element(f"{C}dLbl")
                                etree.SubElement(dl, f"{C}idx", val=str(pt_i))
                                dl.append(make_txpr(1200, True, "dk1"))
                                etree.SubElement(dl, f"{C}dLblPos", val="b")
                                for flag, val in [("showLegendKey", "0"), ("showVal", "1"), ("showCatName", "0"),
                                                  ("showSerName", "0"), ("showPercent", "0"), ("showBubbleSize", "0")]:
                                    etree.SubElement(dl, f"{C}{flag}", val=val)
                                insert_ordered(dLbls, dl, DLBLS_ORDER)

                sm = ser.find(f"{C}smooth")
                if sm is None:
                    insert_ordered(ser, etree.Element(f"{C}smooth", val="0"), SER_LINE_ORDER)
                else:
                    sm.set("val", "0")

    elif kind == "doughnut":
        dChart = plotArea.find(f"{C}doughnutChart")
        if dChart is not None:
            hs = dChart.find(f"{C}holeSize")
            if hs is None:
                insert_ordered(dChart, etree.Element(f"{C}holeSize", val="72"),
                               ["varyColors", "ser", "dLbls", "firstSliceAng", "holeSize", "extLst"])
            else:
                hs.set("val", "72")
            sector_colors = chart_spec.get("sector_colors", ["accent1", "accent3", "accent4", "accent2"])
            for ser in dChart.findall(f"{C}ser"):
                for dp in list(ser.findall(f"{C}dPt")):
                    ser.remove(dp)
                for pt_i, col in enumerate(sector_colors):
                    dPt = etree.Element(f"{C}dPt")
                    etree.SubElement(dPt, f"{C}idx", val=str(pt_i))
                    dsp = etree.SubElement(dPt, f"{C}spPr")
                    dsf = etree.SubElement(dsp, f"{A}solidFill")
                    etree.SubElement(dsf, f"{A}schemeClr", val=col)
                    dln = etree.SubElement(dsp, f"{A}ln", w="19050")  # 1.5pt lt1
                    dlsf = etree.SubElement(dln, f"{A}solidFill")
                    etree.SubElement(dlsf, f"{A}schemeClr", val="lt1")
                    insert_ordered(ser, dPt, SER_PIE_ORDER)
                dLbls = ser.find(f"{C}dLbls")
                if dLbls is not None:
                    old_tx = dLbls.find(f"{C}txPr")
                    if old_tx is not None:
                        dLbls.remove(old_tx)
                    default_lbl_col = (
                        _best_text_slot_on(sector_colors[0], theme_slots)
                        if (theme_slots and sector_colors)
                        else "lt1"
                    )
                    insert_ordered(dLbls, make_txpr(1200, True, default_lbl_col), DLBLS_ORDER)
                    existing_dlbls = {}
                    for dl in dLbls.findall(f"{C}dLbl"):
                        idx_el = dl.find(f"{C}idx")
                        if idx_el is not None:
                            existing_dlbls[int(idx_el.get("val"))] = dl
                    for p_i, col_slot in enumerate(sector_colors):
                        txt_col = _best_text_slot_on(col_slot, theme_slots) if theme_slots else ("dk1" if col_slot == "accent4" else "lt1")
                        dl = existing_dlbls.get(p_i)
                        if dl is None:
                            dl = etree.Element(f"{C}dLbl")
                            etree.SubElement(dl, f"{C}idx", val=str(p_i))
                            insert_ordered(dl, make_txpr(1200, True, txt_col), DLBL_ORDER)
                            for flag, val in [
                                ("showLegendKey", "0"), ("showVal", "0"), ("showCatName", "0"),
                                ("showSerName", "0"), ("showPercent", "1"), ("showBubbleSize", "0"),
                            ]:
                                insert_ordered(dl, etree.Element(f"{C}{flag}", val=val), DLBL_ORDER)
                            insert_ordered(dLbls, dl, DLBLS_ORDER)
                        else:
                            otx = dl.find(f"{C}txPr")
                            if otx is not None:
                                dl.remove(otx)
                            insert_ordered(dl, make_txpr(1200, True, txt_col), DLBL_ORDER)

    elif kind == "radar":
        rChart = plotArea.find(f"{C}radarChart")
        if rChart is not None:
            series_colors = chart_spec.get("series_colors", ["accent1", "accent2", "accent5", "accent3"])
            is_filled = bool(chart_spec.get("filled"))
            for s_idx, ser in enumerate(rChart.findall(f"{C}ser")):
                scol = series_colors[min(s_idx, len(series_colors) - 1)]
                spPr = ser.find(f"{C}spPr")
                if spPr is None:
                    spPr = etree.Element(f"{C}spPr")
                    insert_ordered(ser, spPr, SER_RADAR_ORDER)
                else:
                    spPr.clear()
                if is_filled:
                    sf = etree.SubElement(spPr, f"{A}solidFill")
                    sc_el = etree.SubElement(sf, f"{A}schemeClr", val=scol)
                    etree.SubElement(sc_el, f"{A}alpha", val="28000")
                ln = etree.SubElement(spPr, f"{A}ln", w="19050")  # 1.5pt
                lsf = etree.SubElement(ln, f"{A}solidFill")
                etree.SubElement(lsf, f"{A}schemeClr", val=scol)

                m = ser.find(f"{C}marker")
                if m is None:
                    m = etree.Element(f"{C}marker")
                    insert_ordered(ser, m, SER_RADAR_ORDER)
                else:
                    m.clear()
                etree.SubElement(m, f"{C}symbol", val="circle")
                etree.SubElement(m, f"{C}size", val="6")
                msp = etree.SubElement(m, f"{C}spPr")
                msf = etree.SubElement(msp, f"{A}solidFill")
                etree.SubElement(msf, f"{A}schemeClr", val=scol)
                mln = etree.SubElement(msp, f"{A}ln", w="6350")
                mlsf = etree.SubElement(mln, f"{A}solidFill")
                etree.SubElement(mlsf, f"{A}schemeClr", val="lt1")

                dLbls = ser.find(f"{C}dLbls")
                if dLbls is not None:
                    old_tx = dLbls.find(f"{C}txPr")
                    if old_tx is not None:
                        dLbls.remove(old_tx)
                    insert_ordered(dLbls, make_txpr(1200, True, "dk1"), DLBLS_ORDER)

    elif kind == "scatter":
        sChart = plotArea.find(f"{C}scatterChart")
        if sChart is not None:
            series_colors = chart_spec.get("series_colors", ["accent1", "accent2", "accent5", "accent3"])
            show_line = bool(chart_spec.get("show_line"))
            for s_idx, ser in enumerate(sChart.findall(f"{C}ser")):
                scol = series_colors[min(s_idx, len(series_colors) - 1)]
                spPr = ser.find(f"{C}spPr")
                if spPr is None:
                    spPr = etree.Element(f"{C}spPr")
                    insert_ordered(ser, spPr, SER_SCATTER_ORDER)
                else:
                    spPr.clear()
                if show_line:
                    ln = etree.SubElement(spPr, f"{A}ln", w="19050")
                    lsf = etree.SubElement(ln, f"{A}solidFill")
                    etree.SubElement(lsf, f"{A}schemeClr", val=scol)
                else:
                    ln = etree.SubElement(spPr, f"{A}ln")
                    etree.SubElement(ln, f"{A}noFill")

                m = ser.find(f"{C}marker")
                if m is None:
                    m = etree.Element(f"{C}marker")
                    insert_ordered(ser, m, SER_SCATTER_ORDER)
                else:
                    m.clear()
                etree.SubElement(m, f"{C}symbol", val="circle")
                etree.SubElement(m, f"{C}size", val="9")
                msp = etree.SubElement(m, f"{C}spPr")
                msf = etree.SubElement(msp, f"{A}solidFill")
                etree.SubElement(msf, f"{A}schemeClr", val=scol)
                mln = etree.SubElement(msp, f"{A}ln", w="6350")
                mlsf = etree.SubElement(mln, f"{A}solidFill")
                etree.SubElement(mlsf, f"{A}schemeClr", val="lt1")

                dLbls = ser.find(f"{C}dLbls")
                if dLbls is not None:
                    old_tx = dLbls.find(f"{C}txPr")
                    if old_tx is not None:
                        dLbls.remove(old_tx)
                    insert_ordered(dLbls, make_txpr(1200, True, "dk1"), DLBLS_ORDER)

    elif kind == "bubble":
        bChart = plotArea.find(f"{C}bubbleChart")
        if bChart is not None:
            series_colors = chart_spec.get("series_colors", ["accent1", "accent2", "accent5", "accent3"])
            for s_idx, ser in enumerate(bChart.findall(f"{C}ser")):
                scol = series_colors[min(s_idx, len(series_colors) - 1)]
                spPr = ser.find(f"{C}spPr")
                if spPr is None:
                    spPr = etree.Element(f"{C}spPr")
                    insert_ordered(ser, spPr, SER_BUBBLE_ORDER)
                else:
                    spPr.clear()
                sf = etree.SubElement(spPr, f"{A}solidFill")
                sc_el = etree.SubElement(sf, f"{A}schemeClr", val=scol)
                etree.SubElement(sc_el, f"{A}alpha", val="76000")
                ln = etree.SubElement(spPr, f"{A}ln", w="9525")  # 0.75pt crisp outline
                lsf = etree.SubElement(ln, f"{A}solidFill")
                etree.SubElement(lsf, f"{A}schemeClr", val=scol)

                b3d = ser.find(f"{C}bubble3D")
                if b3d is None:
                    insert_ordered(ser, etree.Element(f"{C}bubble3D", val="0"), SER_BUBBLE_ORDER)
                else:
                    b3d.set("val", "0")

                dLbls = ser.find(f"{C}dLbls")
                if dLbls is not None:
                    old_tx = dLbls.find(f"{C}txPr")
                    if old_tx is not None:
                        dLbls.remove(old_tx)
                    insert_ordered(dLbls, make_txpr(1200, True, "dk1"), DLBLS_ORDER)

    # Enforce strict OOXML CT_DLbl child ordering (idx must be first) on all <c:dLbl> nodes
    dlbl_rank = {tag: i for i, tag in enumerate(DLBL_ORDER)}
    for dl in root.findall(f".//{C}dLbl"):
        children = list(dl)
        sorted_children = sorted(children, key=lambda el: dlbl_rank.get(el.tag.split("}")[-1], 999))
        if [el.tag for el in children] != [el.tag for el in sorted_children]:
            for el in children:
                dl.remove(el)
            for el in sorted_children:
                dl.append(el)

    replace_srgb_with_scheme(root, hex_to_scheme, is_chart=True)
    normalize_fonts_in_tree(root, major_font, minor_font)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _insert_slide_child(root, el, before_tags):
    for idx, child in enumerate(list(root)):
        if etree.QName(child).localname in before_tags:
            root.insert(idx, el)
            return
    root.append(el)


MOTION_PERSONALITIES = {
    "premium": {
        "transition": "fade",
        "transition_speed": "med",
        "transition_ms": 500,
        "animate_dur_ms": 480,
        "animate_stagger_ms": 140,
        "max_stagger_total_ms": 700,
        "skip_cover_animate": True,
    },
    "corporate": {
        "transition": "morph",
        "transition_speed": "med",
        "transition_ms": 600,
        "animate_dur_ms": 360,
        "animate_stagger_ms": 120,
        "max_stagger_total_ms": 700,
        "skip_cover_animate": True,
    },
    "playful": {
        "transition": "fade",
        "transition_speed": "fast",
        "transition_ms": 400,
        "animate_dur_ms": 320,
        "animate_stagger_ms": 100,
        "max_stagger_total_ms": 650,
        "skip_cover_animate": True,
    },
    "energetic": {
        "transition": "push",
        "transition_speed": "fast",
        "transition_ms": 350,
        "animate_dur_ms": 260,
        "animate_stagger_ms": 90,
        "max_stagger_total_ms": 600,
        "skip_cover_animate": True,
    },
}


def resolve_motion_config(
    motion_personality="none",
    transition="none",
    transition_speed=None,
    transition_ms=None,
    animate_dur_ms=None,
    animate_stagger_ms=None,
    animate_max_total_ms=None,
    animate_include_cover=False,
):
    """Resolve unified motion language parameters from optional motion_personality preset + explicit CLI overrides."""
    preset = MOTION_PERSONALITIES.get(motion_personality or "none")
    eff_transition = transition
    if eff_transition == "auto":
        eff_transition = preset["transition"] if preset else "fade"
    eff_speed = transition_speed if transition_speed is not None else (preset["transition_speed"] if preset else "med")
    eff_tr_ms = transition_ms if transition_ms is not None else (preset["transition_ms"] if preset else 700)
    eff_dur_ms = animate_dur_ms if animate_dur_ms is not None else (preset["animate_dur_ms"] if preset else 420)
    eff_stagger = animate_stagger_ms if animate_stagger_ms is not None else (preset["animate_stagger_ms"] if preset else 140)
    eff_max_total = animate_max_total_ms if animate_max_total_ms is not None else (preset["max_stagger_total_ms"] if preset else 700)
    skip_cover_anim = not animate_include_cover
    return {
        "personality": motion_personality if preset else "none",
        "transition": eff_transition,
        "transition_speed": eff_speed,
        "transition_ms": int(eff_tr_ms),
        "animate_dur_ms": int(eff_dur_ms),
        "animate_stagger_ms": int(eff_stagger),
        "max_stagger_total_ms": int(eff_max_total),
        "skip_cover_animate": skip_cover_anim,
    }


def apply_slide_transition(root, transition_kind, speed="med", dur_ms=700):
    """Idempotently inject XSD-valid native slide transition (fade, push, or Morph with Fallback)."""
    if not transition_kind or transition_kind == "none":
        return

    # Remove prior transitions (direct or wrapped in mc:AlternateContent)
    for tr in list(root.findall(f"{P}transition")):
        root.remove(tr)
    for ac in list(root.findall(f"{MC}AlternateContent")):
        if ac.find(f".//{P}transition") is not None:
            root.remove(ac)

    if transition_kind == "morph":
        ac = etree.Element(f"{MC}AlternateContent", nsmap={"mc": MC_NS})
        choice = etree.SubElement(ac, f"{MC}Choice", Requires="p159", nsmap={"p159": P159_NS})
        tr_m = etree.SubElement(choice, f"{P}transition", spd=speed, nsmap={"p14": P14_NS})
        tr_m.set(f"{P14}dur", str(int(dur_ms)))
        etree.SubElement(tr_m, f"{P159}morph", option="byObject")
        fb = etree.SubElement(ac, f"{MC}Fallback")
        tr_f = etree.SubElement(fb, f"{P}transition", spd=speed)
        etree.SubElement(tr_f, f"{P}fade")
        el = ac
    elif transition_kind == "push":
        tr = etree.Element(f"{P}transition", spd=speed)
        etree.SubElement(tr, f"{P}push", dir="l")
        el = tr
    else:  # fade
        tr = etree.Element(f"{P}transition", spd=speed)
        etree.SubElement(tr, f"{P}fade")
        el = tr

    _insert_slide_child(root, el, {"timing", "extLst"})


def _extract_elem_bbox_in(el, layout_ph_boxes=None):
    """Return (x, y, w, h) in inches for a slide spTree child, falling back to layout placeholder bbox."""
    xf = el.find(f"{P}xfrm")
    if xf is None:
        xf = el.find(f".//{A}xfrm")
    if xf is not None:
        off, ext = xf.find(f"{A}off"), xf.find(f"{A}ext")
        if off is not None and ext is not None:
            x = int(off.get("x", 0)) / 914400.0
            y = int(off.get("y", 0)) / 914400.0
            w = int(ext.get("cx", 0)) / 914400.0
            h = int(ext.get("cy", 0)) / 914400.0
            if w > 0 or h > 0:
                return (x, y, w, h)
    if layout_ph_boxes:
        ph = el.find(f".//{P}ph")
        if ph is not None and ph.get("idx") in layout_ph_boxes:
            return layout_ph_boxes[ph.get("idx")]
    return (0.0, 0.0, 0.0, 0.0)


def _ensure_unique_spids(spTree):
    """Ensure every cNvPr/@id in spTree is strictly unique (fixes PptxGenJS hardcoded sldNum id=25 collision)."""
    used = set()
    max_id = 1
    nodes = []
    for cnv in spTree.findall(f".//{P}cNvPr"):
        raw = cnv.get("id")
        try:
            v = int(raw)
        except (TypeError, ValueError):
            v = 0
        if v > max_id:
            max_id = v
        nodes.append((cnv, v))
    for cnv, v in nodes:
        if v <= 0 or v in used:
            max_id += 1
            cnv.set("id", str(max_id))
            used.add(max_id)
        else:
            used.add(v)


def _group_animation_targets(spTree, layout_name="", layout_ph_boxes=None):
    """Collect and group slide content shapes into cohesive logical blocks in visual reading order.

    Returns a list of non-empty spid lists: [[spid, ...], [spid, ...], ...].
    - Never truncates mid-slide (eliminates the old max_targets=6 cutoff bug).
    - Keeps chrome (PH_眉标, PH_标题, PH_页码, DECO_*) and diagram stage axes/gridlines static.
    - Groups cohesive visual modules (KPI cards, TOC rows, quadrants, roadmap quarters, chart panels,
      waterfall bars, process flow cards + icons) so each logical block fades in together in natural
      reading order (top -> bottom, left -> right, main visual before bottom takeaway).
    """
    skip_names = {"PH_眉标", "PH_页码", "PH_标题"}
    static_diag_prefixes = (
        "DIAG_waterfall_grid_",
        "DIAG_waterfall_axis",
        "DIAG_matrix_yaxis",
        "DIAG_matrix_xaxis",
        "DIAG_parent_trunk",
        "DIAG_parent_bus",
    )

    elems = []
    for order_idx, child in enumerate(spTree):
        lname = etree.QName(child).localname
        if lname not in ("sp", "graphicFrame", "pic", "grpSp"):
            continue
        cnv = child.find(f".//{P}cNvPr")
        if cnv is None or not cnv.get("id"):
            continue
        spid = cnv.get("id")
        nm = cnv.get("name", "")
        if nm in skip_names or nm.startswith("DECO_") or nm.startswith(static_diag_prefixes):
            continue
        ph = child.find(f".//{P}ph")
        if ph is not None and ph.get("type") in ("sldNum", "dt", "ftr", "hdr", "title"):
            continue
        if lname == "sp" and not nm.startswith(("DIAG_", "ICON_")):
            has_txt = any((t.text or "").strip() for t in child.findall(f".//{A}t"))
            if not has_txt:
                continue
        bbox = _extract_elem_bbox_in(child, layout_ph_boxes)
        elems.append({
            "spid": spid,
            "name": nm,
            "tag": lname,
            "x": bbox[0],
            "y": bbox[1],
            "w": bbox[2],
            "h": bbox[3],
            "cx": bbox[0] + bbox[2] / 2.0,
            "cy": bbox[1] + bbox[3] / 2.0,
            "order": order_idx,
        })

    if not elems:
        return []

    by_name = {}
    for e in elems:
        by_name.setdefault(e["name"], []).append(e)

    assigned = set()
    groups = []

    def add_group(items):
        spids = []
        for it in items:
            if it["spid"] not in assigned:
                assigned.add(it["spid"])
                spids.append(it["spid"])
        if spids:
            groups.append(spids)

    def by_names(*names):
        out = []
        for nm in names:
            out.extend(by_name.get(nm, []))
        return out

    has_diag = any(e["name"].startswith("DIAG_") for e in elems)

    if has_diag:
        # Logical grouping for L13 native consulting diagrams (waterfall, order, parent, matrix, etc.)
        bottom_takeaway = [e for e in elems if e["name"] == "PH_导语" or (e["name"].startswith("PH_") and e["y"] >= 5.5)]
        takeaway_ids = {e["spid"] for e in bottom_takeaway}
        diag_elems = [e for e in elems if e["name"].startswith("DIAG_") and e["spid"] not in takeaway_ids]
        icon_elems = [e for e in elems if e["name"].startswith("ICON_") and e["spid"] not in takeaway_ids]

        step_buckets = {}
        step_x_ranges = {}

        for e in diag_elems:
            nm = e["name"]
            m_wf_conn = re.match(r"^DIAG_waterfall_conn_(\d+)$", nm)
            m_ord_arr = re.match(r"^DIAG_order_arrow_(\d+)$", nm)
            m_tail = re.search(r"_(\d+)$", nm)
            if m_wf_conn:
                # Bridge connector from bar k -> k+1 appears with bar k+1
                key = (1, int(m_wf_conn.group(1)) + 1)
            elif m_ord_arr:
                # Forward arrow from step k -> k+1 appears with step k+1
                key = (1, int(m_ord_arr.group(1)) + 1)
            elif any(tok in nm for tok in ("_root_", "_hub_", "_core_")):
                key = (0, 0)
            elif m_tail:
                idx_val = int(m_tail.group(1))
                # Keep overlap/pyramid right-side info cards aligned with their step or after main shapes
                band = 2 if "_info_" in nm else 1
                key = (band, idx_val)
            else:
                key = (1, int(round(e["x"])))

            step_buckets.setdefault(key, []).append(e)
            if e["w"] > 0.4:
                cur = step_x_ranges.get(key)
                x0, x1 = e["x"], e["x"] + e["w"]
                step_x_ranges[key] = (min(cur[0], x0), max(cur[1], x1)) if cur else (x0, x1)

        # Attach each ICON_* to the diagram step whose horizontal box contains it (or nearest step)
        for ic in icon_elems:
            best_key = None
            for k, (x0, x1) in step_x_ranges.items():
                if x0 - 0.15 <= ic["cx"] <= x1 + 0.15:
                    best_key = k
                    break
            if best_key is None and step_x_ranges:
                best_key = min(
                    step_x_ranges.keys(),
                    key=lambda k: abs(ic["cx"] - (step_x_ranges[k][0] + step_x_ranges[k][1]) / 2.0),
                )
            if best_key is not None:
                step_buckets.setdefault(best_key, []).append(ic)

        for k in sorted(step_buckets.keys()):
            bucket = sorted(step_buckets[k], key=lambda e: (round(e["y"], 2), round(e["x"], 2), e["order"]))
            add_group(bucket)

        # Any remaining non-takeaway content before takeaway
        rem_mid = [e for e in elems if e["spid"] not in assigned and e["spid"] not in takeaway_ids]
        if rem_mid:
            rem_mid.sort(key=lambda e: (round(e["y"] / 0.8), round(e["x"], 2), e["order"]))
            for e in rem_mid:
                add_group([e])

        if bottom_takeaway:
            add_group(bottom_takeaway)

    elif layout_name.startswith(("L01_", "L10_", "L14_", "L15_")):
        add_group(by_names("PH_导语"))
        add_group(by_names("PH_正文"))

    elif layout_name.startswith(("L02_", "L16_")):
        add_group(by_names("PH_导语"))
        for k in range(1, 6):
            add_group(by_names(f"PH_目录序号_{k}", f"PH_目录条目_{k}", f"PH_目录页码_{k}"))

    elif layout_name.startswith("L03_"):
        add_group(by_names("PH_KPI数字"))
        add_group(by_names("PH_导语"))

    elif layout_name.startswith("L04_"):
        add_group(by_names("PH_KPI标签", "PH_KPI数字", "PH_KPI同比", "PH_导语"))
        for k in range(1, 4):
            add_group(by_names(f"PH_KPI标签_{k}", f"PH_KPI同比_{k}", f"PH_KPI数字_{k}"))

    elif layout_name.startswith("L17_"):
        for k in range(1, 5):
            add_group(by_names(f"PH_KPI标签_{k}", f"PH_KPI数字_{k}", f"PH_KPI同比_{k}"))
        add_group(by_names("PH_导语"))

    elif layout_name.startswith("L05_"):
        # Visual-importance hierarchy: Hero KPI anchor -> Primary chart/visual -> Supporting bullets
        add_group(by_names("PH_KPI数字", "PH_KPI标签"))
        visuals = [e for e in elems if e["spid"] not in assigned and (e["tag"] in ("graphicFrame", "pic") or e["name"].startswith("FIX_"))]
        visuals.sort(key=lambda e: (round(e["x"], 2), round(e["y"], 2)))
        add_group(visuals)
        add_group(by_names("PH_正文"))

    elif layout_name.startswith(("L18_", "L20_")):
        visuals = [e for e in elems if e["spid"] not in assigned and (e["tag"] in ("graphicFrame", "pic") or e["name"].startswith("FIX_"))]
        visuals.sort(key=lambda e: (round(e["x"], 2), round(e["y"], 2)))
        add_group(visuals)
        add_group(by_names("PH_KPI数字", "PH_KPI标签"))
        add_group(by_names("PH_正文"))

    elif layout_name.startswith("L09_"):
        add_group(by_names("PH_KPI数字", "PH_KPI标签"))
        add_group(by_names("PH_正文"))
        visuals = [e for e in elems if e["spid"] not in assigned and (e["tag"] in ("graphicFrame", "pic") or e["name"].startswith("FIX_"))]
        visuals.sort(key=lambda e: (round(e["x"], 2), round(e["y"], 2)))
        add_group(visuals)

    elif layout_name.startswith("L06_"):
        gframes = sorted([e for e in elems if e["tag"] == "graphicFrame"], key=lambda e: e["x"])
        left_vis = [gframes[0]] if len(gframes) >= 1 else []
        right_vis = [gframes[1]] if len(gframes) >= 2 else []
        for e in elems:
            if e["name"].startswith("FIX_"):
                (left_vis if e["cx"] < 6.667 else right_vis).append(e)
        add_group(by_names("PH_KPI标签_左") + left_vis + by_names("PH_正文_左"))
        add_group(by_names("PH_KPI标签_右") + right_vis + by_names("PH_正文_右"))

    elif layout_name.startswith(("L07_", "L08_")):
        for q in ("Q1", "Q2", "Q3", "Q4"):
            add_group(by_names(f"PH_KPI标签_{q}", f"PH_导语_{q}", f"PH_正文_{q}"))

    elif layout_name.startswith("L19_"):
        for k in range(1, 4):
            add_group(by_names(f"PH_栏标_{k}", f"PH_栏题_{k}", f"PH_正文_{k}"))

    elif layout_name.startswith("L11_"):
        add_group(by_names("PH_KPI数字", "PH_KPI标签"))
        for k in range(1, 6):
            add_group(by_names(f"PH_要点指标_{k}", f"PH_要点正文_{k}"))

    elif layout_name.startswith("L12_"):
        # Top full-width chart enters FIRST, then the 3 bottom insight cards left-to-right
        top_charts = [e for e in elems if e["tag"] in ("graphicFrame", "pic") or e["name"].startswith("FIX_")]
        add_group(top_charts)
        for k in range(1, 4):
            add_group(by_names(f"PH_要点标签_{k}", f"PH_正文_{k}"))

    elif layout_name.startswith("L21_"):
        add_group(by_names("PH_导语"))

    # Fallback / catch-all: any remaining unassigned shapes sorted in natural reading order (top->bottom, left->right)
    leftovers = [e for e in elems if e["spid"] not in assigned]
    if leftovers:
        leftovers.sort(key=lambda e: (round(e["y"] / 0.9), round(e["x"], 2), e["order"]))
        for e in leftovers:
            add_group([e])

    return groups


def _append_fade_effect_par(parent_child_tn, spid, node_type, delay_ms, dur_ms, nid_box):
    """Append one standard PowerPoint entrance fade-in <p:par> (set visible + animEffect fade)."""
    par = etree.SubElement(parent_child_tn, f"{P}par")
    cTn = etree.SubElement(
        par, f"{P}cTn",
        id=str(nid_box[0]), presetID="10", presetClass="entr", presetSubtype="0",
        fill="hold", grpId="0", nodeType=node_type,
    )
    nid_box[0] += 1
    st = etree.SubElement(cTn, f"{P}stCondLst")
    etree.SubElement(st, f"{P}cond", delay=str(int(delay_ms)))
    ch = etree.SubElement(cTn, f"{P}childTnLst")

    set_el = etree.SubElement(ch, f"{P}set")
    cBhvr_set = etree.SubElement(set_el, f"{P}cBhvr")
    cTn_set = etree.SubElement(cBhvr_set, f"{P}cTn", id=str(nid_box[0]), dur="1", fill="hold")
    nid_box[0] += 1
    st_set = etree.SubElement(cTn_set, f"{P}stCondLst")
    etree.SubElement(st_set, f"{P}cond", delay="0")
    tgt_set = etree.SubElement(cBhvr_set, f"{P}tgtEl")
    etree.SubElement(tgt_set, f"{P}spTgt", spid=str(spid))
    attr_set = etree.SubElement(cBhvr_set, f"{P}attrNameLst")
    etree.SubElement(attr_set, f"{P}attrName").text = "style.visibility"
    to_el = etree.SubElement(set_el, f"{P}to")
    etree.SubElement(to_el, f"{P}strVal", val="visible")

    anim = etree.SubElement(ch, f"{P}animEffect", transition="in", filter="fade")
    cBhvr_a = etree.SubElement(anim, f"{P}cBhvr")
    etree.SubElement(cBhvr_a, f"{P}cTn", id=str(nid_box[0]), dur=str(int(dur_ms)))
    nid_box[0] += 1
    tgt_a = etree.SubElement(cBhvr_a, f"{P}tgtEl")
    etree.SubElement(tgt_a, f"{P}spTgt", spid=str(spid))


def apply_restrained_animation(
    root,
    mode="none",
    trigger="auto",
    dur_ms=420,
    stagger_ms=140,
    max_total_ms=700,
    skip_cover=True,
    layout_name="",
    layout_ph_boxes=None,
):
    """Idempotently inject XSD-valid, visual-hierarchy logical-group fade-in entrance timing.

    - Restraint (motion-art-direction): cover slides (L01_/L14_/L15_/AL01_) remain static on arrival by default
      unless skip_cover=False so opening frame lands with full impact.
    - Total Stagger Cap (animation-principles): in `auto` mode, effective per-group stagger is
      automatically compressed when (N - 1) * stagger_ms > max_total_ms (default 700ms)
      so dense slides strictly respect the <= max_total_ms cap.
    - In `auto` mode: wraps all logical blocks in ONE auto-starting mainSeq container (`delay="0"`),
      where Group 0 starts at `0ms` (`afterEffect`, siblings `withEffect`), Group 1 at `eff_stagger`
      (`withEffect`), Group 2 at `2 * eff_stagger`, etc. — smooth cascading reveal with zero clicks.
    - In `click` mode: creates one `delay="indefinite"` click group per logical block (`clickEffect`
      for the first element + `withEffect` for co-grouped elements so one click reveals one block).
    """
    if not mode or mode == "none":
        return

    for tm in list(root.findall(f"{P}timing")):
        root.remove(tm)

    if skip_cover and layout_name.startswith(("L01_", "L14_", "L15_", "AL01_", "A01_")):
        return

    spTree = root.find(f".//{P}spTree")
    if spTree is None:
        return

    _ensure_unique_spids(spTree)
    groups = _group_animation_targets(spTree, layout_name=layout_name, layout_ph_boxes=layout_ph_boxes)
    if not groups:
        return

    timing = etree.Element(f"{P}timing")
    tnLst = etree.SubElement(timing, f"{P}tnLst")
    par_root = etree.SubElement(tnLst, f"{P}par")
    cTn_root = etree.SubElement(par_root, f"{P}cTn", id="1", dur="indefinite", restart="never", nodeType="tmRoot")
    child_root = etree.SubElement(cTn_root, f"{P}childTnLst")
    seq = etree.SubElement(child_root, f"{P}seq", concurrent="1", nextAc="seek")
    cTn_seq = etree.SubElement(seq, f"{P}cTn", id="2", dur="indefinite", nodeType="mainSeq")
    child_seq = etree.SubElement(cTn_seq, f"{P}childTnLst")

    nid_box = [3]

    if trigger == "click":
        for grp in groups:
            par1 = etree.SubElement(child_seq, f"{P}par")
            cTn1 = etree.SubElement(par1, f"{P}cTn", id=str(nid_box[0]), fill="hold")
            nid_box[0] += 1
            st1 = etree.SubElement(cTn1, f"{P}stCondLst")
            etree.SubElement(st1, f"{P}cond", delay="indefinite")
            ch1 = etree.SubElement(cTn1, f"{P}childTnLst")

            par2 = etree.SubElement(ch1, f"{P}par")
            cTn2 = etree.SubElement(par2, f"{P}cTn", id=str(nid_box[0]), fill="hold")
            nid_box[0] += 1
            st2 = etree.SubElement(cTn2, f"{P}stCondLst")
            etree.SubElement(st2, f"{P}cond", delay="0")
            ch2 = etree.SubElement(cTn2, f"{P}childTnLst")

            for m_idx, spid in enumerate(grp):
                ntype = "clickEffect" if m_idx == 0 else "withEffect"
                _append_fade_effect_par(ch2, spid, ntype, 0, dur_ms, nid_box)
    else:
        # Standard PowerPoint single auto-entry container with cumulative per-group stagger delays
        par1 = etree.SubElement(child_seq, f"{P}par")
        cTn1 = etree.SubElement(par1, f"{P}cTn", id=str(nid_box[0]), fill="hold")
        nid_box[0] += 1
        st1 = etree.SubElement(cTn1, f"{P}stCondLst")
        etree.SubElement(st1, f"{P}cond", delay="0")
        ch1 = etree.SubElement(cTn1, f"{P}childTnLst")

        par2 = etree.SubElement(ch1, f"{P}par")
        cTn2 = etree.SubElement(par2, f"{P}cTn", id=str(nid_box[0]), fill="hold")
        nid_box[0] += 1
        st2 = etree.SubElement(cTn2, f"{P}stCondLst")
        etree.SubElement(st2, f"{P}cond", delay="0")
        ch2 = etree.SubElement(cTn2, f"{P}childTnLst")

        n_groups = len(groups)
        eff_stagger = int(stagger_ms)
        if n_groups >= 2 and max_total_ms and (n_groups - 1) * eff_stagger > int(max_total_ms):
            eff_stagger = max(1, int(int(max_total_ms) // (n_groups - 1)))

        for g_idx, grp in enumerate(groups):
            delay_ms = g_idx * eff_stagger
            for m_idx, spid in enumerate(grp):
                ntype = "afterEffect" if (g_idx == 0 and m_idx == 0) else "withEffect"
                _append_fade_effect_par(ch2, spid, ntype, delay_ms, dur_ms, nid_box)

    prevC = etree.SubElement(seq, f"{P}prevCondLst")
    c_p = etree.SubElement(prevC, f"{P}cond", evt="onPrev", delay="0")
    t_p = etree.SubElement(c_p, f"{P}tgtEl")
    etree.SubElement(t_p, f"{P}sldTgt")
    nextC = etree.SubElement(seq, f"{P}nextCondLst")
    c_n = etree.SubElement(nextC, f"{P}cond", evt="onNext", delay="0")
    t_n = etree.SubElement(c_n, f"{P}tgtEl")
    etree.SubElement(t_n, f"{P}sldTgt")

    _insert_slide_child(root, timing, {"extLst"})


def _escape_xml_attr(value):
    clean = _CTRL_CHAR_RE.sub("", str(value))
    return (
        clean.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def validate_theme_obj(theme_obj):
    """Fail-fast validation of --theme JSON matching apply_theme.js semantics."""
    if not isinstance(theme_obj, dict) or not theme_obj.get("name"):
        raise ValueError("theme.name is required. Nothing was changed.")
    colors = theme_obj.get("colors") if isinstance(theme_obj.get("colors"), dict) else theme_obj
    if not isinstance(colors, dict):
        raise ValueError("theme.colors must be an object mapping the 12 theme slots. Nothing was changed.")
    normalized_colors = {}
    for slot in THEME_SLOTS:
        raw_val = colors.get(slot)
        if not isinstance(raw_val, str) or not _HEX6_RE.match(raw_val):
            raise ValueError(
                f"theme.colors.{slot} is {raw_val!r}; it must be six hex digits with no '#' "
                f"(slots: {' '.join(THEME_SLOTS)}). Nothing was changed."
            )
        normalized_colors[slot] = raw_val.upper()
    return _escape_xml_attr(theme_obj["name"]), normalized_colors


def inject_theme_xml(theme_xml_bytes, theme_obj):
    """Apply validated 12-slot clrScheme and theme name onto theme1.xml in memory."""
    escaped_name, norm_colors = validate_theme_obj(theme_obj)
    xml_str = theme_xml_bytes.decode("utf-8")
    scheme = (
        f'<a:clrScheme name="{escaped_name}">'
        + "".join(f'<a:{k}><a:srgbClr val="{norm_colors[k]}"/></a:{k}>' for k in THEME_SLOTS)
        + "</a:clrScheme>"
    )
    out = re.sub(r"<a:clrScheme\b[\s\S]*?</a:clrScheme>", lambda _: scheme, xml_str, count=1)
    out = re.sub(
        r'(<a:(?:theme|fontScheme)\b[^>]*?\bname=")[^"]*"',
        lambda m: f'{m.group(1)}{escaped_name}"',
        out,
    )
    if scheme not in out:
        raise ValueError(
            "ppt/theme/theme1.xml has no <a:clrScheme> to replace; "
            "this script expects a valid theme part. Nothing was changed."
        )
    return out.encode("utf-8")


def scan_package_fail_fast(zscan):
    """Full-package read-only fail-fast check BEFORE any srgbClr rewrite or temp file creation."""
    names = zscan.namelist()
    theme_part = "ppt/theme/theme1.xml"
    if theme_part not in names:
        raise ValueError(f"Package has no {theme_part}. Nothing was changed.")
    raw_theme_bytes = zscan.read(theme_part)
    if b"<a:clrScheme" not in raw_theme_bytes:
        raise ValueError(f"{theme_part} has no <a:clrScheme>. Nothing was changed.")

    for nm in names:
        if not nm.endswith(".xml"):
            continue
        xml_text = zscan.read(nm).decode("utf-8", errors="replace")
        bad_srgb = _BAD_SRGB_RE.search(xml_text)
        if bad_srgb:
            raise ValueError(
                f"{nm!r} has an <a:srgbClr> whose val is {bad_srgb.group(1)!r}, not six hex digits. "
                "Usually a scheme slot was passed to a hex-only option. Nothing was changed."
            )
        for m in _PRST_DASH_RE.finditer(xml_text):
            val = m.group(1).strip()
            if val not in VALID_DASHES:
                raise ValueError(
                    f"{nm!r} has an <a:prstDash> whose val is {m.group(1)!r}, which is not a valid dash style "
                    f"(allowed: {' '.join(sorted(VALID_DASHES))}). Nothing was changed."
                )
    return raw_theme_bytes


def polish_pptx(
    pptx_path,
    chart_specs,
    major_font,
    minor_font,
    layout_ph_order,
    transition="none",
    transition_speed=None,
    transition_ms=None,
    transition_skip_cover=False,
    animate="none",
    animate_trigger="auto",
    animate_dur_ms=None,
    animate_stagger_ms=None,
    animate_max_total_ms=None,
    animate_include_cover=False,
    motion_personality="none",
    animate_only=False,
    theme_obj=None,
    out_path=None,
    theme_only=False,
    bento_effects=False,
):
    motion_cfg = resolve_motion_config(
        motion_personality=motion_personality,
        transition=transition,
        transition_speed=transition_speed,
        transition_ms=transition_ms,
        animate_dur_ms=animate_dur_ms,
        animate_stagger_ms=animate_stagger_ms,
        animate_max_total_ms=animate_max_total_ms,
        animate_include_cover=animate_include_cover,
    )
    eff_transition = motion_cfg["transition"]
    eff_tr_speed = motion_cfg["transition_speed"]
    eff_tr_ms = motion_cfg["transition_ms"]
    eff_anim_dur = motion_cfg["animate_dur_ms"]
    eff_anim_stagger = motion_cfg["animate_stagger_ms"]
    eff_anim_max_total = motion_cfg["max_stagger_total_ms"]
    eff_skip_cover_anim = motion_cfg["skip_cover_animate"]
    # Step 1: Validate --theme JSON inputs before opening or writing any file
    if theme_obj is not None:
        validate_theme_obj(theme_obj)

    layout_ph_names = {}
    layout_titles = {}
    layout_ph_boxes = {}
    slide_to_layout = {}

    with zipfile.ZipFile(pptx_path, "r") as zscan:
        # Step 2: Full-package read-only fail-fast scan (theme1.xml, srgbClr, prstDash) BEFORE any rewrite
        raw_theme_bytes = scan_package_fail_fast(zscan)

        # Step 3: Inject updated <a:clrScheme> into theme1.xml in memory
        updated_theme_bytes = (
            inject_theme_xml(raw_theme_bytes, theme_obj) if theme_obj is not None else raw_theme_bytes
        )

        # Step 4: Build hex -> schemeClr lookup from the UPDATED in-memory theme1.xml (never stale Office palette)
        hex_to_scheme = build_hex_to_scheme(updated_theme_bytes)
        theme_slots = extract_theme_slots(updated_theme_bytes)
        is_dark_theme = _hex_luminance(theme_slots.get("lt1", "FFFFFF")) < _hex_luminance(theme_slots.get("dk1", "111111"))

        # Preserve existing theme1.xml major/minor fonts when neither --theme nor --major-font/--minor-font was supplied
        if not major_font or not minor_font:
            _troot = etree.fromstring(updated_theme_bytes)
            _mj_el = _troot.find(f".//{A}fontScheme/{A}majorFont/{A}latin")
            _mn_el = _troot.find(f".//{A}fontScheme/{A}minorFont/{A}latin")
            if not major_font:
                existing_mj = (_mj_el.get("typeface") or "").strip() if _mj_el is not None else ""
                major_font = existing_mj if existing_mj and existing_mj not in ("Calibri Light", "Calibri", "Arial") else "Source Han Serif CN"
            if not minor_font:
                existing_mn = (_mn_el.get("typeface") or "").strip() if _mn_el is not None else ""
                minor_font = existing_mn if existing_mn and existing_mn not in ("Calibri Light", "Calibri", "Arial") else "Source Han Sans CN"

        if not theme_only:
            for nm in zscan.namelist():
                if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", nm):
                    lr = etree.fromstring(zscan.read(nm))
                    csld = lr.find(f"{P}cSld")
                    lname = csld.get("name", "") if csld is not None else ""
                    layout_titles[nm] = lname
                    canonical = layout_ph_order.get(lname, [])
                    non_num_phs = [
                        sp for sp in lr.findall(f".//{P}sp")
                        if (ph := sp.find(f".//{P}ph")) is not None
                        and ph.get("idx")
                        and ph.get("type") != "sldNum"
                    ]
                    # If the master omits unbound PH_图表/PH_表格 placeholders (V12 best practice),
                    # align canonical names without shifting subsequent placeholder indices.
                    if canonical and len(non_num_phs) < len(canonical):
                        filtered = [n for n in canonical if not n.startswith(("PH_图表", "PH_表格"))]
                        if len(filtered) == len(non_num_phs):
                            canonical = filtered
                    ph_map = {}
                    ph_boxes = {}
                    seq = 0
                    for sp in lr.findall(f".//{P}sp"):
                        ph = sp.find(f".//{P}ph")
                        if ph is not None and ph.get("idx"):
                            idx_val = ph.get("idx")
                            ph_boxes[idx_val] = _extract_elem_bbox_in(sp)
                            if ph.get("type") == "sldNum":
                                ph_map[idx_val] = "PH_页码"
                            else:
                                if seq < len(canonical):
                                    ph_map[idx_val] = canonical[seq]
                                seq += 1
                    layout_ph_names[nm] = ph_map
                    layout_ph_boxes[nm] = ph_boxes
                elif re.match(r"^ppt/slides/_rels/slide\d+\.xml\.rels$", nm):
                    rr = etree.fromstring(zscan.read(nm))
                    sname = nm.replace("ppt/slides/_rels/", "ppt/slides/").replace(".rels", "")
                    for rel in rr:
                        if "slideLayout" in (rel.get("Type") or ""):
                            slide_to_layout[sname] = rel.get("Target", "").replace("../", "ppt/")

    target_path = out_path or pptx_path
    target_dir = os.path.dirname(os.path.abspath(target_path)) or "."
    os.makedirs(target_dir, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(
        prefix=os.path.basename(target_path) + ".", suffix=".tmp", dir=target_dir
    )
    os.close(fd)

    # Step 5 & 6: Single-pass rewrite to temp file + atomic os.replace with try/finally cleanup
    try:
        with zipfile.ZipFile(pptx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.is_dir():
                    continue
                name = item.filename
                data = updated_theme_bytes if name == "ppt/theme/theme1.xml" else zin.read(name)

                if name.endswith(".xml") and b'<c:crossesAt val="autoZero"/>' in data:
                    data = data.replace(b'<c:crossesAt val="autoZero"/>', b'<c:crosses val="autoZero"/>')

                if theme_only:
                    zout.writestr(name, data)
                    continue

                if animate_only:
                    if re.match(r"^ppt/slides/slide\d+\.xml$", name):
                        root = etree.fromstring(data)
                        slide_num_m = re.search(r"slide(\d+)\.xml$", name)
                        s_num = int(slide_num_m.group(1)) if slide_num_m else 1
                        if eff_transition != "none" and not (transition_skip_cover and s_num == 1):
                            apply_slide_transition(root, eff_transition, speed=eff_tr_speed, dur_ms=eff_tr_ms)
                        if animate != "none":
                            lay_path = slide_to_layout.get(name, "")
                            apply_restrained_animation(
                                root,
                                mode=animate,
                                trigger=animate_trigger,
                                dur_ms=eff_anim_dur,
                                stagger_ms=eff_anim_stagger,
                                max_total_ms=eff_anim_max_total,
                                skip_cover=eff_skip_cover_anim,
                                layout_name=layout_titles.get(lay_path, ""),
                                layout_ph_boxes=layout_ph_boxes.get(lay_path),
                            )
                        data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    zout.writestr(name, data)
                    continue

                if name == "ppt/theme/theme1.xml":
                    root = etree.fromstring(data)
                    for tag, fname in [("majorFont", major_font), ("minorFont", minor_font)]:
                        fnode = root.find(f".//{A}fontScheme/{A}{tag}")
                        if fnode is not None:
                            for sub, val in [("latin", fname), ("ea", fname), ("cs", "")]:
                                el = fnode.find(f"{A}{sub}")
                                if el is not None:
                                    el.set("typeface", val)
                            for fscript in fnode.findall(f"{A}font"):
                                if fscript.get("script") in ("Hans", "Hant"):
                                    fscript.set("typeface", fname)
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

                elif name == "docProps/app.xml":
                    txt = data.decode("utf-8", errors="replace")
                    txt = txt.replace("<vt:lpstr>Arial</vt:lpstr>", f"<vt:lpstr>{minor_font}</vt:lpstr>")
                    data = txt.encode("utf-8")

                elif re.match(r"^ppt/(slides/slide|slideLayouts/slideLayout|slideMasters/slideMaster)\d+\.xml$", name):
                    root = etree.fromstring(data)
                    replace_srgb_with_scheme(root, hex_to_scheme, is_chart=False)
                    normalize_fonts_in_tree(root, major_font, minor_font)

                    ph_map = layout_ph_names.get(name) or layout_ph_names.get(slide_to_layout.get(name, ""), {})
                    for sp in root.findall(f".//{P}sp"):
                        cnv = sp.find(f".//{P}cNvPr")
                        sp_name = cnv.get("name", "") if cnv is not None else ""
                        ph = sp.find(f".//{P}ph")
                        if ph is not None and ph.get("idx") in ph_map and cnv is not None:
                            sp_name = ph_map[ph.get("idx")]
                            cnv.set("name", sp_name)

                        if sp_name.startswith("DECO_节点_"):
                            prst = sp.find(f".//{A}prstGeom")
                            if prst is not None:
                                prst.set("prst", "ellipse")

                        if sp_name.startswith("DECO_BENTO_"):
                            prst = sp.find(f".//{A}prstGeom")
                            if prst is not None:
                                prst.set("prst", "roundRect")
                            if bento_effects and re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", name):
                                apply_bento_subtle_effects(sp, is_dark_theme)

                        if sp_name.startswith("DECO_PASTEL_"):
                            prst = sp.find(f".//{A}prstGeom")
                            if prst is not None:
                                prst.set("prst", "roundRect")
                                av = prst.find(f"{A}avLst")
                                if av is None:
                                    av = etree.SubElement(prst, f"{A}avLst")
                                av.clear()
                                etree.SubElement(av, f"{A}gd", name="adj", fmla="val 9000")
                            if bento_effects and re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", name):
                                apply_bento_subtle_effects(sp, is_dark_theme)

                        if sp_name.startswith("DECO_PILL_"):
                            prst = sp.find(f".//{A}prstGeom")
                            if prst is not None:
                                prst.set("prst", "roundRect")
                                av = prst.find(f"{A}avLst")
                                if av is None:
                                    av = etree.SubElement(prst, f"{A}avLst")
                                av.clear()
                                etree.SubElement(av, f"{A}gd", name="adj", fmla="val 50000")

                        if sp_name.startswith("DECO_TAPE_"):
                            prst = sp.find(f".//{A}prstGeom")
                            if prst is not None:
                                prst.set("prst", "roundRect")
                                av = prst.find(f"{A}avLst")
                                if av is None:
                                    av = etree.SubElement(prst, f"{A}avLst")
                                av.clear()
                                etree.SubElement(av, f"{A}gd", name="adj", fmla="val 12000")
                            sf_tape = sp.find(f"{P}spPr/{A}solidFill/{A}schemeClr")
                            if sf_tape is not None and sf_tape.find(f"{A}alpha") is None:
                                etree.SubElement(sf_tape, f"{A}alpha", val="72000")

                        if sp_name.startswith("DECO_") and any(
                            k in sp_name
                            for k in ("短块", "底色", "节点", "朱砂标", "短标", "框底", "色块", "点睛条", "硬阴影", "构成主块", "构成点睛块", "PILL_", "TAPE_")
                        ):
                            spPr = sp.find(f"{P}spPr")
                            if spPr is not None:
                                ln = spPr.find(f"{A}ln")
                                if ln is None:
                                    ln = etree.SubElement(spPr, f"{A}ln")
                                else:
                                    ln.attrib.clear()
                                    ln.clear()
                                etree.SubElement(ln, f"{A}noFill")

                        cur_layout_name = layout_titles.get(name) or layout_titles.get(slide_to_layout.get(name, ""), "")
                        if (
                            sp_name in ("PH_KPI标签_Q1", "PH_正文_Q1")
                            and cur_layout_name == "L07_四象限归因"
                            and not bento_effects
                        ):
                            bpr = sp.find(f".//{A}bodyPr")
                            if bpr is not None:
                                bpr.set("lIns", "109728")

                        if (
                            sp_name in ("PH_眉标", "PH_标题")
                            and cur_layout_name == "L15_上下分割封面"
                        ):
                            lboxes = layout_ph_boxes.get(name) or layout_ph_boxes.get(slide_to_layout.get(name, ""), {})
                            ph_idx = ph.get("idx") if ph is not None else None
                            box_x = lboxes[ph_idx][0] if ph_idx in lboxes else _extract_elem_bbox_in(sp)[0]
                            if abs(box_x - 0.667) <= 0.02:
                                bpr = sp.find(f".//{A}bodyPr")
                                if bpr is not None:
                                    bpr.set("lIns", "355600")  # 28pt (~0.389in)
                                    bpr.set("rIns", "304800")  # 24pt (~0.333in)

                        if sp_name == "FIX_环形中心数字":
                            bpr = sp.find(f".//{A}bodyPr")
                            if bpr is not None:
                                bpr.set("rIns", "347472")

                    for ln in root.findall(f".//{A}ln"):
                        if ln.get("w") == "0":
                            del ln.attrib["w"]
                            ln.clear()
                            etree.SubElement(ln, f"{A}noFill")

                    for tcPr in root.findall(f".//{A}tcPr"):
                        tcPr.set("marL", "73152")
                        tcPr.set("marR", "73152")
                        tcPr.set("marT", "54864")
                        tcPr.set("marB", "54864")

                    for bodyPr in root.findall(f".//{A}bodyPr"):
                        for na in list(bodyPr.findall(f"{A}normAutofit")):
                            bodyPr.remove(na)
                        for sp_af in list(bodyPr.findall(f"{A}spAutoFit")):
                            bodyPr.remove(sp_af)

                    # Strip unpopulated blocking chart/table placeholder <p:sp> overlays on slides
                    # that already contain a native <p:graphicFrame>, preventing click interception in PowerPoint/WPS.
                    # Note: PptxGenJS drops type="tbl" when serializing <p:ph>, emitting a typeless <p:ph idx="..."/>,
                    # so we match type in ("chart", "tbl", None), PH_图表/PH_表格 names, OR geometric overlap with any graphicFrame.
                    if re.match(r"^ppt/slides/slide\d+\.xml$", name):
                        spTree = root.find(f".//{P}spTree")
                        gframes = spTree.findall(f"{P}graphicFrame") if spTree is not None else []
                        pics = spTree.findall(f"{P}pic") if spTree is not None else []
                        if gframes or pics:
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
                            for sp in list(spTree.findall(f"{P}sp")):
                                ph = sp.find(f".//{P}ph")
                                if ph is None:
                                    continue
                                ph_type = ph.get("type")
                                if ph_type in ("sldNum", "dt", "ftr", "hdr"):
                                    continue
                                has_text = any((t.text or "").strip() for t in sp.findall(f".//{A}t"))
                                if has_text:
                                    continue
                                cnv = sp.find(f".//{P}cNvPr")
                                sp_name = cnv.get("name", "") if cnv is not None else ""
                                sp_box = _bbox_emu(sp)
                                overlaps_gf = bool(
                                    gf_bboxes and sp_box and any(
                                        sp_box[0] < gb[2] and gb[0] < sp_box[2] and sp_box[1] < gb[3] and gb[1] < sp_box[3]
                                        for gb in gf_bboxes
                                    )
                                )
                                if gframes and (ph_type in ("chart", "tbl", None) or sp_name.startswith(("PH_图表", "PH_表格")) or overlaps_gf):
                                    spTree.remove(sp)
                                elif pics and (ph_type == "pic" or sp_name.startswith("PH_配图")):
                                    spTree.remove(sp)

                    if re.match(r"^ppt/slides/slide\d+\.xml$", name):
                        slide_num_m = re.search(r"slide(\d+)\.xml$", name)
                        s_num = int(slide_num_m.group(1)) if slide_num_m else 1
                        if eff_transition != "none" and not (transition_skip_cover and s_num == 1):
                            apply_slide_transition(root, eff_transition, speed=eff_tr_speed, dur_ms=eff_tr_ms)
                        if animate != "none":
                            lay_path = slide_to_layout.get(name, "")
                            apply_restrained_animation(
                                root,
                                mode=animate,
                                trigger=animate_trigger,
                                dur_ms=eff_anim_dur,
                                stagger_ms=eff_anim_stagger,
                                max_total_ms=eff_anim_max_total,
                                skip_cover=eff_skip_cover_anim,
                                layout_name=layout_titles.get(lay_path, ""),
                                layout_ph_boxes=layout_ph_boxes.get(lay_path),
                            )

                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

                elif re.match(r"^ppt/(notesSlides/notesSlide|notesMasters/notesMaster)\d+\.xml$", name):
                    root = etree.fromstring(data)
                    replace_srgb_with_scheme(root, hex_to_scheme, is_chart=False)
                    normalize_fonts_in_tree(root, major_font, minor_font)
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

                elif re.match(r"^ppt/charts/chart\d+\.xml$", name):
                    spec = chart_specs.get(name, {})
                    data = polish_chart_xml(data, spec, hex_to_scheme, major_font, minor_font, theme_slots=theme_slots)

                zout.writestr(name, data)

        if os.path.exists(target_path):
            os.chmod(tmp_path, os.stat(target_path).st_mode & 0o777)
        os.replace(tmp_path, target_path)
    finally:
        if os.path.exists(tmp_path):
            os.unlink(tmp_path)

    extras = []
    if theme_obj is not None:
        extras.append(f"theme={theme_obj.get('name')}")
    if theme_only:
        extras.append("theme_only")
    if bento_effects and not theme_only:
        extras.append("bento_effects")
    if motion_cfg["personality"] != "none" and not theme_only and (eff_transition != "none" or animate != "none"):
        extras.append(f"motion={motion_cfg['personality']}")
    if eff_transition != "none" and not theme_only:
        extras.append(f"transition={eff_transition}({eff_tr_speed})")
    if animate != "none" and not theme_only:
        extras.append(f"animate={animate}({animate_trigger},dur={eff_anim_dur}ms,cap<={eff_anim_max_total}ms)")
    suffix = f" [{', '.join(extras)}]" if extras else ""
    print(f"Polished OOXML successfully: {target_path}{suffix}")


def main():
    parser = argparse.ArgumentParser(description="Generic OOXML theme injector & post-processor for commercial PPTX templates.")
    parser.add_argument("pptx_path", help="Target PPTX file to polish (in place unless --out is given)")
    parser.add_argument("chart_specs", nargs="?", help="Optional JSON file mapping ppt/charts/chartN.xml -> spec")
    parser.add_argument("--theme", dest="theme_json", help="Optional theme JSON ({name, colors:{dk1..folHlink}} or flat) to inject in memory before polishing")
    parser.add_argument("--out", dest="out_path", help="Optional output PPTX path (defaults to in-place atomic replace)")
    parser.add_argument("--theme-only", action="store_true", help="Only validate, inject --theme, fix crossesAt, and strip ZIP dir entries (drop-in parity with legacy apply_theme.js)")
    parser.add_argument("--bento-effects", action="store_true", help="Apply whitelisted 100%% schemeClr linear micro-gradient + <=8%% ambient shadow to keynote_bento master cards ONLY")
    parser.add_argument("--major-font", default=None, help="Override major font (defaults to theme.headFontFace or 'Source Han Serif CN')")
    parser.add_argument("--minor-font", default=None, help="Override minor font (defaults to theme.bodyFontFace or 'Source Han Sans CN')")
    parser.add_argument("--ph-map-json", help="Optional JSON overriding layout placeholder order map")
    parser.add_argument("--motion-personality", choices=["none", "premium", "corporate", "playful", "energetic"], default="none", help="Unified motion language preset (motion-art-direction)")
    parser.add_argument("--transition", choices=["none", "auto", "fade", "morph", "push"], default="none", help="Optional native slide transition ('auto' follows --motion-personality)")
    parser.add_argument("--transition-speed", choices=["slow", "med", "fast"], default=None)
    parser.add_argument("--transition-ms", type=int, default=None, help="Transition duration in ms (for Morph p14:dur)")
    parser.add_argument("--transition-skip-cover", action="store_true", help="Do not apply transition to slide 1 (cover)")
    parser.add_argument("--animate", choices=["none", "fade_in"], default="none", help="Optional minimal entrance animation")
    parser.add_argument("--animate-trigger", choices=["auto", "click"], default="auto")
    parser.add_argument("--animate-dur-ms", type=int, default=None, help="Per-block fade-in duration in ms")
    parser.add_argument("--animate-stagger-ms", type=int, default=None, help="Base per-logical-block stagger delay in ms")
    parser.add_argument("--animate-max-total-ms", type=int, default=None, help="Cap total stagger span per slide in ms (default: 700)")
    parser.add_argument("--animate-include-cover", action="store_true", help="Also animate cover slide (default keeps L01/AL01 cover static on arrival)")
    parser.add_argument("--animate-only", action="store_true", help="Only rewrite slide entrance timing (and optional transition), preserving all charts/themes/visuals verbatim")
    args = parser.parse_args()

    try:
        theme_obj = json.load(open(args.theme_json, encoding="utf-8")) if args.theme_json else None
        chart_specs = json.load(open(args.chart_specs, encoding="utf-8")) if args.chart_specs else {}
        ph_order = json.load(open(args.ph_map_json, encoding="utf-8")) if args.ph_map_json else DEFAULT_LAYOUT_PH_ORDER
        major_font = args.major_font or (theme_obj.get("headFontFace") if isinstance(theme_obj, dict) else None)
        minor_font = args.minor_font or (theme_obj.get("bodyFontFace") if isinstance(theme_obj, dict) else None)
        polish_pptx(
            args.pptx_path,
            chart_specs,
            major_font,
            minor_font,
            ph_order,
            transition=args.transition,
            transition_speed=args.transition_speed,
            transition_ms=args.transition_ms,
            transition_skip_cover=args.transition_skip_cover,
            animate=args.animate,
            animate_trigger=args.animate_trigger,
            animate_dur_ms=args.animate_dur_ms,
            animate_stagger_ms=args.animate_stagger_ms,
            animate_max_total_ms=args.animate_max_total_ms,
            animate_include_cover=args.animate_include_cover,
            motion_personality=args.motion_personality,
            animate_only=args.animate_only,
            theme_obj=theme_obj,
            out_path=args.out_path,
            theme_only=args.theme_only,
            bento_effects=args.bento_effects,
        )
    except (ValueError, FileNotFoundError, json.JSONDecodeError, zipfile.BadZipFile) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
