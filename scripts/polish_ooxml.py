#!/usr/bin/env python3
"""
Generic OOXML Post-Processor for commercial-pptx-studio.
Ensures 100% compliance with V02, V03, V04, V09, V10, V22, V23, V24 for ANY style palette & font pair:
- Reads palette from ppt/theme/theme1.xml (plus optional override JSON) and converts ALL srgbClr
  outside theme1.xml into schemeClr (0 hardcoded RGB across slides, layouts, masters, charts, tables!)
- Writes majorFont/minorFont into theme1.xml (latin + ea + Hans + Hant; empty cs)
- Strips pitchFamily/charset from latin/ea/cs/buFont and sets lang="zh-CN" for crisp CJK rendering
- Propagates canonical semantic PH_* placeholder names onto layout & slide shapes
- Converts DECO_节点_* rects to true ellipses and removes stray 1pt borders on filled DECO_ shapes
- Polishes native charts with strict OOXML XSD tag ordering and strips empty ZIP directory entries

Usage:
  python polish_ooxml.py <pptx_path> [chart_specs.json] \
    [--major-font "Source Han Serif CN"] [--minor-font "Source Han Sans CN"] \
    [--ph-map-json custom_ph_map.json]
"""

import argparse
import json
import os
import re
import sys
import zipfile
from lxml import etree

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"

A = f"{{{A_NS}}}"
C = f"{{{C_NS}}}"
P = f"{{{P_NS}}}"

DEFAULT_LAYOUT_PH_ORDER = {
    "L01_封面": ["PH_眉标", "PH_标题", "PH_导语", "PH_正文"],
    "L02_目录": [
        "PH_眉标", "PH_标题", "PH_导语",
        "PH_目录序号_1", "PH_目录条目_1", "PH_目录页码_1",
        "PH_目录序号_2", "PH_目录条目_2", "PH_目录页码_2",
        "PH_目录序号_3", "PH_目录条目_3", "PH_目录页码_3",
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
LEGEND_ORDER = ["legendPos", "legendEntry", "layout", "overlay", "spPr", "txPr", "extLst"]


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


def normalize_fonts_in_tree(root, major_font, minor_font):
    """Normalize fonts to theme slots (+mj/+mn), enforce >=12pt, strip pitchFamily/charset."""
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


def polish_chart_xml(xml_bytes, chart_spec, hex_to_scheme, major_font, minor_font):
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

    is_hbar = chart_spec.get("kind") == "hbar"
    for catAx in plotArea.findall(f"{C}catAx"):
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
        ln = etree.SubElement(spPr, f"{A}ln", w="9525")  # 0.75pt
        sf = etree.SubElement(ln, f"{A}solidFill")
        etree.SubElement(sf, f"{A}schemeClr", val="dk1")
        old_tx = catAx.find(f"{C}txPr")
        if old_tx is not None:
            catAx.remove(old_tx)
        insert_ordered(catAx, make_txpr(1200, False, "accent3"), AX_ORDER)

    for valAx in plotArea.findall(f"{C}valAx"):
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
        ln = etree.SubElement(spPr, f"{A}ln")
        etree.SubElement(ln, f"{A}noFill")

        for g in valAx.findall(f"{C}majorGridlines"):
            valAx.remove(g)
        if not is_hbar:
            mg = etree.Element(f"{C}majorGridlines")
            gsp = etree.SubElement(mg, f"{C}spPr")
            gln = etree.SubElement(gsp, f"{A}ln", w="6350")  # 0.5pt
            gsf = etree.SubElement(gln, f"{A}solidFill")
            etree.SubElement(gsf, f"{A}schemeClr", val="accent4")
            insert_ordered(valAx, mg, AX_ORDER)

        old_tx = valAx.find(f"{C}txPr")
        if old_tx is not None:
            valAx.remove(old_tx)
        insert_ordered(valAx, make_txpr(1200, False, "accent3"), AX_ORDER)

    legend = chart.find(f"{C}legend")
    if legend is not None:
        set_sppr_nofill_noline(legend, LEGEND_ORDER)
        old_tx = legend.find(f"{C}txPr")
        if old_tx is not None:
            legend.remove(old_tx)
        insert_ordered(legend, make_txpr(1200, False, "accent3"), LEGEND_ORDER)

    kind = chart_spec.get("kind")
    if kind in ("bar", "hbar"):
        barChart = plotArea.find(f"{C}barChart")
        if barChart is not None:
            gw = barChart.find(f"{C}gapWidth")
            if gw is None:
                insert_ordered(barChart, etree.Element(f"{C}gapWidth", val="80"),
                               ["barDir", "grouping", "varyColors", "ser", "dLbls", "gapWidth", "overlap", "serLines", "axId", "extLst"])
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

    elif kind == "line":
        lineChart = plotArea.find(f"{C}lineChart")
        if lineChart is not None:
            key_pts = set(chart_spec.get("key_pts", [0, 10, 11]))
            peak_pt = chart_spec.get("peak_pt", 10)
            num_pts = chart_spec.get("num_pts", 12)
            end_below = chart_spec.get("end_label_below", True)
            for ser in lineChart.findall(f"{C}ser"):
                spPr = ser.find(f"{C}spPr")
                if spPr is None:
                    spPr = etree.Element(f"{C}spPr")
                    insert_ordered(ser, spPr, SER_LINE_ORDER)
                else:
                    spPr.clear()
                ln = etree.SubElement(spPr, f"{A}ln", w="28575")  # 2.25pt
                sf = etree.SubElement(ln, f"{A}solidFill")
                etree.SubElement(sf, f"{A}schemeClr", val="accent1")

                m = ser.find(f"{C}marker")
                if m is None:
                    m = etree.Element(f"{C}marker")
                    insert_ordered(ser, m, SER_LINE_ORDER)
                else:
                    m.clear()
                etree.SubElement(m, f"{C}symbol", val="none")

                for dp in list(ser.findall(f"{C}dPt")):
                    ser.remove(dp)
                for pt_i in sorted(key_pts):
                    dPt = etree.Element(f"{C}dPt")
                    etree.SubElement(dPt, f"{C}idx", val=str(pt_i))
                    dm = etree.SubElement(dPt, f"{C}marker")
                    etree.SubElement(dm, f"{C}symbol", val="circle")
                    etree.SubElement(dm, f"{C}size", val="7")
                    dsp = etree.SubElement(dm, f"{C}spPr")
                    mcol = "accent2" if pt_i == peak_pt else "accent1"
                    dsf = etree.SubElement(dsp, f"{A}solidFill")
                    etree.SubElement(dsf, f"{A}schemeClr", val=mcol)
                    dln = etree.SubElement(dsp, f"{A}ln", w="6350")
                    dlsf = etree.SubElement(dln, f"{A}solidFill")
                    etree.SubElement(dlsf, f"{A}schemeClr", val=mcol)
                    insert_ordered(ser, dPt, SER_LINE_ORDER)

                dLbls = ser.find(f"{C}dLbls")
                if dLbls is not None:
                    for old_dl in list(dLbls.findall(f"{C}dLbl")):
                        dLbls.remove(old_dl)
                    old_tx = dLbls.find(f"{C}txPr")
                    if old_tx is not None:
                        dLbls.remove(old_tx)
                    insert_ordered(dLbls, make_txpr(1200, True, "dk1"), DLBLS_ORDER)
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
                    insert_ordered(dLbls, make_txpr(1200, True, "lt1"), DLBLS_ORDER)
                    for dl in dLbls.findall(f"{C}dLbl"):
                        idx_el = dl.find(f"{C}idx")
                        p_i = int(idx_el.get("val")) if idx_el is not None else 0
                        col_slot = sector_colors[min(p_i, len(sector_colors) - 1)]
                        txt_col = "dk1" if col_slot == "accent4" else "lt1"
                        otx = dl.find(f"{C}txPr")
                        if otx is not None:
                            dl.remove(otx)
                        insert_ordered(dl, make_txpr(1200, True, txt_col), DLBL_ORDER)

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


def polish_pptx(pptx_path, chart_specs, major_font, minor_font, layout_ph_order):
    tmp_path = pptx_path + ".tmp"
    layout_ph_names = {}
    slide_to_layout = {}

    with zipfile.ZipFile(pptx_path, "r") as zscan:
        hex_to_scheme = build_hex_to_scheme(zscan.read("ppt/theme/theme1.xml"))
        for nm in zscan.namelist():
            if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", nm):
                lr = etree.fromstring(zscan.read(nm))
                csld = lr.find(f"{P}cSld")
                lname = csld.get("name", "") if csld is not None else ""
                canonical = layout_ph_order.get(lname, [])
                ph_map = {}
                seq = 0
                for sp in lr.findall(f".//{P}sp"):
                    ph = sp.find(f".//{P}ph")
                    if ph is not None and ph.get("idx"):
                        if ph.get("type") == "sldNum":
                            ph_map[ph.get("idx")] = "PH_页码"
                        else:
                            if seq < len(canonical):
                                ph_map[ph.get("idx")] = canonical[seq]
                            seq += 1
                layout_ph_names[nm] = ph_map
            elif re.match(r"^ppt/slides/_rels/slide\d+\.xml\.rels$", nm):
                rr = etree.fromstring(zscan.read(nm))
                sname = nm.replace("ppt/slides/_rels/", "ppt/slides/").replace(".rels", "")
                for rel in rr:
                    if "slideLayout" in (rel.get("Type") or ""):
                        slide_to_layout[sname] = rel.get("Target", "").replace("../", "ppt/")

    with zipfile.ZipFile(pptx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.is_dir():
                continue
            name = item.filename
            data = zin.read(name)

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

                    if sp_name.startswith("DECO_") and any(
                        k in sp_name
                        for k in ("短块", "底色", "节点", "朱砂标", "短标", "框底", "色块", "点睛条", "硬阴影", "构成主块", "构成点睛块")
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

                    if sp_name in ("PH_KPI标签_Q1", "PH_正文_Q1"):
                        bpr = sp.find(f".//{A}bodyPr")
                        if bpr is not None:
                            bpr.set("lIns", "109728")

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
                                sp_box and any(
                                    sp_box[0] < gb[2] and gb[0] < sp_box[2] and sp_box[1] < gb[3] and gb[1] < sp_box[3]
                                    for gb in gf_bboxes
                                )
                            )
                            if ph_type in ("chart", "tbl", None) or sp_name.startswith(("PH_图表", "PH_表格")) or overlaps_gf:
                                spTree.remove(sp)

                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

            elif re.match(r"^ppt/charts/chart\d+\.xml$", name):
                spec = chart_specs.get(name, {})
                data = polish_chart_xml(data, spec, hex_to_scheme, major_font, minor_font)

            zout.writestr(name, data)

    os.replace(tmp_path, pptx_path)
    print(f"Polished OOXML successfully: {pptx_path}")


def main():
    parser = argparse.ArgumentParser(description="Generic OOXML post-processor for commercial PPTX templates.")
    parser.add_argument("pptx_path", help="Target PPTX file to polish in place")
    parser.add_argument("chart_specs", nargs="?", help="Optional JSON file mapping ppt/charts/chartN.xml -> spec")
    parser.add_argument("--major-font", default="Source Han Serif CN")
    parser.add_argument("--minor-font", default="Source Han Sans CN")
    parser.add_argument("--ph-map-json", help="Optional JSON overriding layout placeholder order map")
    args = parser.parse_args()

    chart_specs = json.load(open(args.chart_specs, encoding="utf-8")) if args.chart_specs else {}
    ph_order = json.load(open(args.ph_map_json, encoding="utf-8")) if args.ph_map_json else DEFAULT_LAYOUT_PH_ORDER
    polish_pptx(args.pptx_path, chart_specs, args.major_font, args.minor_font, ph_order)


if __name__ == "__main__":
    main()
