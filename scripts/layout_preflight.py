#!/usr/bin/env python3
"""
Fast Typography & Line-Wrap Preflight Warning Engine for commercial-pptx-studio.

Uses measured Source Han Sans/Serif CN ASCII/digit/punctuation metrics from
`registry/font_metrics.json` (with CJK ideographs uniformly at 1.0em) to flag
high-risk orphan wraps, vertical box overflows, and table cell line-wraps in ~30ms
BEFORE launching LibreOffice.

Positioning:
  PowerPoint (DirectWrite), WPS, and LibreOffice (HarfBuzz) differ in CJK kinsoku
  rules, punctuation compression, CJK-Latin kerning, and text box insets. Therefore,
  this script is a deterministic PRE-WARNING tool with a configurable 5-8% safety
  margin (default 6%), NOT an exact substitute for 1920x1080 rendered or real-device QA.

Usage:
  python layout_preflight.py <pptx_path> [--safety-margin 0.06] [--json out.json] [--strict]
"""

import argparse
import json
import os
import re
import sys
import time
import zipfile
from pathlib import Path
from lxml import etree

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = f"{{{A_NS}}}"
P = f"{{{P_NS}}}"

EMU_PER_IN = 914400.0
EMU_PER_PT = 12700.0
METRICS_PATH = Path(__file__).resolve().parent.parent / "registry" / "font_metrics.json"

# Punctuation/tokens that should attach to preceding glyph (simple kinsoku approximation)
NO_LINE_START = set("，。、；：！？）》】」”’,.!?;:%")


def load_metrics():
    if METRICS_PATH.exists():
        return json.loads(METRICS_PATH.read_text(encoding="utf-8"))
    return {"cjk_default_em": 1.0, "fonts": {}}


def resolve_font_name(tf, major_font, minor_font):
    if not tf:
        return minor_font
    if tf.startswith("+mj"):
        return major_font
    if tf.startswith("+mn"):
        return minor_font
    if "Serif" in tf or "宋" in tf:
        return "Source Han Serif CN"
    return "Source Han Sans CN"


def char_em(ch, font_name, bold, metrics):
    key = f"{font_name}|{'bold' if bold else 'regular'}"
    table = metrics.get("fonts", {}).get(key) or metrics.get("fonts", {}).get("Source Han Sans CN|regular", {})
    if ch in table:
        return table[ch]
    cp = ord(ch)
    if cp < 128:
        return 0.60 if bold else 0.55
    return metrics.get("cjk_default_em", 1.0)


def tokenize_runs(runs_data, metrics):
    """Split styled runs into indivisible wrapping units: Latin/number words stay together, CJK chars break."""
    tokens = []  # list of (text, width_pt, em_units, max_sz_pt)
    buf_txt = []
    buf_w = 0.0
    buf_em = 0.0
    buf_sz = 0.0

    def flush():
        nonlocal buf_txt, buf_w, buf_em, buf_sz
        if buf_txt:
            tokens.append(("".join(buf_txt), buf_w, buf_em, buf_sz))
            buf_txt, buf_w, buf_em, buf_sz = [], 0.0, 0.0, 0.0

    for text, font_name, sz_pt, bold, spc_pt in runs_data:
        for ch in text:
            em = char_em(ch, font_name, bold, metrics)
            w = em * sz_pt + max(0.0, spc_pt)
            is_latin_word = ch.isascii() and (ch.isalnum() or ch in ".,%+-/")
            if is_latin_word:
                buf_txt.append(ch)
                buf_w += w
                buf_em += em
                buf_sz = max(buf_sz, sz_pt)
            else:
                flush()
                tokens.append((ch, w, em, sz_pt))
    flush()
    return tokens


def simulate_wrap(tokens, max_w_pt):
    """Greedy line-wrapping simulation returning list of (line_text, line_w_pt, line_em, line_max_sz_pt)."""
    if not tokens:
        return []
    lines = []
    cur_txt = []
    cur_w = 0.0
    cur_em = 0.0
    cur_sz = 0.0

    for tok_txt, tok_w, tok_em, tok_sz in tokens:
        if not cur_txt:
            if tok_txt.isspace():
                continue
            cur_txt.append(tok_txt)
            cur_w = tok_w
            cur_em = tok_em
            cur_sz = tok_sz
            continue

        # Allow trailing punctuation to squeeze slightly onto current line
        eff_limit = max_w_pt * 1.03 if (len(tok_txt) == 1 and tok_txt in NO_LINE_START) else max_w_pt
        if cur_w + tok_w <= eff_limit:
            cur_txt.append(tok_txt)
            cur_w += tok_w
            cur_em += tok_em
            cur_sz = max(cur_sz, tok_sz)
        else:
            lines.append(("".join(cur_txt).strip(), cur_w, cur_em, cur_sz))
            if tok_txt.isspace():
                cur_txt, cur_w, cur_em, cur_sz = [], 0.0, 0.0, 0.0
            else:
                cur_txt = [tok_txt]
                cur_w = tok_w
                cur_em = tok_em
                cur_sz = tok_sz

    if cur_txt:
        lines.append(("".join(cur_txt).strip(), cur_w, cur_em, cur_sz))
    return [ln for ln in lines if ln[0]]


def get_bbox_in(el):
    xfrm = el.find(f".//{A}xfrm")
    if xfrm is None:
        return None
    off, ext = xfrm.find(f"{A}off"), xfrm.find(f"{A}ext")
    if off is None or ext is None:
        return None
    return (
        int(off.get("x", 0)) / EMU_PER_IN,
        int(off.get("y", 0)) / EMU_PER_IN,
        int(ext.get("cx", 0)) / EMU_PER_IN,
        int(ext.get("cy", 0)) / EMU_PER_IN,
    )


def get_shape_name(el):
    cnv = el.find(f".//{P}cNvPr")
    return cnv.get("name", "") if cnv is not None else ""


def resolve_placeholder_defaults(sp, lroot, major_font, minor_font):
    """Resolve inherited bbox, bodyPr insets, default font size, bold, and typeface from slideLayout."""
    bb = get_bbox_in(sp)
    default_sz = 14.0
    default_bold = False
    default_font = minor_font
    layout_bpr = None

    ph = sp.find(f".//{P}ph")
    if ph is not None and lroot is not None:
        ph_idx = ph.get("idx")
        ph_type = ph.get("type")
        for lsp in lroot.findall(f".//{P}spTree/{P}sp"):
            lph = lsp.find(f".//{P}ph")
            if lph is None:
                continue
            matched = (ph_idx is not None and lph.get("idx") == ph_idx) or (
                ph_idx is None and ph_type is not None and lph.get("type") == ph_type
            )
            if not matched:
                continue
            if bb is None or bb[2] <= 0 or bb[3] <= 0:
                lbb = get_bbox_in(lsp)
                if lbb and lbb[2] > 0 and lbb[3] > 0:
                    bb = lbb
            layout_bpr = lsp.find(f"{P}txBody/{A}bodyPr")
            dpr = lsp.find(f".//{A}defRPr")
            if dpr is None:
                dpr = lsp.find(f".//{A}rPr")
            if dpr is not None:
                if dpr.get("sz"):
                    default_sz = int(dpr.get("sz")) / 100.0
                if dpr.get("b") == "1":
                    default_bold = True
                for tag in ("ea", "latin"):
                    fel = dpr.find(f"{A}{tag}")
                    if fel is not None and fel.get("typeface"):
                        default_font = resolve_font_name(fel.get("typeface"), major_font, minor_font)
                        break
            break
    return bb, layout_bpr, default_sz, default_bold, default_font


def extract_para_runs(p_el, default_font, default_sz, default_bold, major_font, minor_font):
    runs_data = []
    for r in p_el.findall(f"{A}r"):
        t_el = r.find(f"{A}t")
        txt = (t_el.text or "") if t_el is not None else ""
        if not txt:
            continue
        rpr = r.find(f"{A}rPr")
        sz_pt = int(rpr.get("sz")) / 100.0 if (rpr is not None and rpr.get("sz")) else default_sz
        bold = (rpr.get("b") == "1") if (rpr is not None and rpr.get("b") is not None) else default_bold
        spc_pt = int(rpr.get("spc")) / 100.0 if (rpr is not None and rpr.get("spc")) else 0.0
        font_name = default_font
        if rpr is not None:
            for tag in ("ea", "latin"):
                fel = rpr.find(f"{A}{tag}")
                if fel is not None and fel.get("typeface"):
                    font_name = resolve_font_name(fel.get("typeface"), major_font, minor_font)
                    break
        runs_data.append((txt, font_name, sz_pt, bold, spc_pt))
    return runs_data


def preflight_pptx(pptx_path, safety_margin=0.06):
    t0 = time.perf_counter()
    metrics = load_metrics()
    warnings = []
    box_count = 0
    cell_count = 0

    with zipfile.ZipFile(pptx_path, "r") as z:
        names = z.namelist()
        theme_root = etree.fromstring(z.read("ppt/theme/theme1.xml"))
        mj_el = theme_root.find(f".//{A}fontScheme/{A}majorFont/{A}latin")
        mn_el = theme_root.find(f".//{A}fontScheme/{A}minorFont/{A}latin")
        major_font = resolve_font_name(mj_el.get("typeface") if mj_el is not None else "", "Source Han Serif CN", "Source Han Sans CN")
        minor_font = resolve_font_name(mn_el.get("typeface") if mn_el is not None else "", "Source Han Serif CN", "Source Han Sans CN")

        layouts = {}
        for lf in names:
            if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", lf):
                layouts[lf] = etree.fromstring(z.read(lf))

        slide_files = sorted(
            [n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
            key=lambda s: int(re.search(r"slide(\d+)", s).group(1)),
        )

        for idx, sf in enumerate(slide_files):
            pnum = idx + 1
            sroot = etree.fromstring(z.read(sf))
            lroot = None
            rel_path = sf.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            if rel_path in names:
                rroot = etree.fromstring(z.read(rel_path))
                for rel in rroot:
                    if "slideLayout" in (rel.get("Type") or ""):
                        target = rel.get("Target", "").replace("../", "ppt/")
                        lroot = layouts.get(target)
                        break

            # 1. Inspect slide textboxes
            for sp in sroot.findall(f".//{P}spTree/{P}sp"):
                txBody = sp.find(f"{P}txBody")
                if txBody is None:
                    continue
                full_txt = "".join(t.text or "" for t in txBody.findall(f".//{A}t")).strip()
                if not full_txt:
                    continue
                ph = sp.find(f".//{P}ph")
                if ph is not None and ph.get("type") in ("sldNum", "dt", "ftr", "hdr"):
                    continue
                nm = get_shape_name(sp)
                bb, layout_bpr, def_sz, def_bold, def_font = resolve_placeholder_defaults(
                    sp, lroot, major_font, minor_font
                )
                if bb is None or bb[2] <= 0 or bb[3] <= 0:
                    continue
                bpr = txBody.find(f"{A}bodyPr")
                eff_bpr = bpr if bpr is not None else layout_bpr
                if eff_bpr is not None and (eff_bpr.get("vert") not in (None, "horz") or eff_bpr.get("rot")):
                    continue

                box_count += 1
                _, _, w, h = bb

                def _ins(attr, default_emu):
                    for node in (bpr, layout_bpr):
                        if node is not None and node.get(attr) is not None:
                            return int(node.get(attr)) / EMU_PER_IN
                    return default_emu / EMU_PER_IN

                l_ins = _ins("lIns", 91440)
                r_ins = _ins("rIns", 91440)
                t_ins = _ins("tIns", 45720)
                b_ins = _ins("bIns", 45720)

                raw_uw_pt = max(14.0, (w - l_ins - r_ins) * 72.0)
                safe_uw_pt = raw_uw_pt * (1.0 - safety_margin)
                uh_pt = max(12.0, (h - t_ins - b_ins) * 72.0)

                total_h_raw_pt = 0.0
                total_h_safe_pt = 0.0
                for p_idx, p_el in enumerate(txBody.findall(f"{A}p")):
                    runs_data = extract_para_runs(p_el, def_font, def_sz, def_bold, major_font, minor_font)
                    if not runs_data:
                        continue
                    tokens = tokenize_runs(runs_data, metrics)
                    raw_wrapped = simulate_wrap(tokens, raw_uw_pt)
                    safe_wrapped = simulate_wrap(tokens, safe_uw_pt)
                    if not raw_wrapped:
                        continue

                    # Paragraph spacing & line height
                    line_mult = 1.20
                    spc_extra_pt = 0.0
                    ppr = p_el.find(f"{A}pPr")
                    if ppr is not None:
                        spc_pct = ppr.find(f"{A}lnSpc/{A}spcPct")
                        if spc_pct is not None and spc_pct.get("val"):
                            try:
                                line_mult = max(1.0, min(2.2, int(spc_pct.get("val")) / 100000.0))
                            except ValueError:
                                pass
                        for tag in ("spcBef", "spcAft"):
                            pts_el = ppr.find(f"{A}{tag}/{A}spcPts")
                            if pts_el is not None and pts_el.get("val"):
                                spc_extra_pt += int(pts_el.get("val")) / 100.0

                    total_h_raw_pt += sum(ln[3] * line_mult for ln in raw_wrapped) + spc_extra_pt
                    total_h_safe_pt += sum(ln[3] * line_mult for ln in safe_wrapped) + spc_extra_pt

                    # Pass 1 (actual width): HIGH-confidence orphan wrap (avoids shrink pushing whole tokens onto last line)
                    flagged_orphan = False
                    if len(raw_wrapped) >= 2 and raw_uw_pt >= 72.0:
                        last_txt, last_w, last_em, last_sz = raw_wrapped[-1]
                        clean_last = last_txt.strip("。，、；：！？）)】」”’")
                        if last_em <= 2.45 and len(clean_last) <= 3 and raw_wrapped[0][2] >= 5.0:
                            flagged_orphan = True
                            warnings.append({
                                "slide": f"P{pnum:02d}",
                                "severity": "HIGH",
                                "kind": "ORPHAN_WRAP",
                                "target": nm or f"shape#{box_count}",
                                "para_index": p_idx + 1,
                                "lines": len(raw_wrapped),
                                "last_line": last_txt,
                                "overflow_em": round(last_em, 1),
                                "detail": (
                                    f"P{pnum:02d} {nm} 第{p_idx+1}段实际净宽下折成{len(raw_wrapped)}行，"
                                    f"末行孤字 '{last_txt}'（约{last_em:.1f}字宽），建议精简 {max(1, int(round(last_em + 0.5)))} 字"
                                ),
                            })

                    # Pass 2 (safety margin 5-8%): NEAR_EDGE warning for boxes hovering right at 1-line wrap boundary
                    if not flagged_orphan and len(raw_wrapped) == 1 and len(safe_wrapped) >= 2 and raw_uw_pt >= 72.0:
                        util_pct = round(raw_wrapped[0][1] / raw_uw_pt * 100.0, 1)
                        last_txt = safe_wrapped[-1][0]
                        warnings.append({
                            "slide": f"P{pnum:02d}",
                            "severity": "NEAR_EDGE",
                            "kind": "NEAR_EDGE_WRAP",
                            "target": nm or f"shape#{box_count}",
                            "para_index": p_idx + 1,
                            "utilization_pct": util_pct,
                            "risk_tail": last_txt,
                            "detail": (
                                f"P{pnum:02d} {nm} 第{p_idx+1}段行宽占用 {util_pct}%（超过 {int((1-safety_margin)*100)}% 安全线），"
                                f"跨平台可能将 '{last_txt}' 折至次行，建议预留 1–2 字余量"
                            ),
                        })

                # Flag HEIGHT_OVERFLOW (HIGH if raw exceeds, NEAR_EDGE if only safety-margin height exceeds)
                if total_h_raw_pt > uh_pt * 1.08 and (total_h_raw_pt - uh_pt) > 6.0:
                    warnings.append({
                        "slide": f"P{pnum:02d}",
                        "severity": "HIGH",
                        "kind": "HEIGHT_OVERFLOW",
                        "target": nm or f"shape#{box_count}",
                        "est_height_pt": round(total_h_raw_pt, 1),
                        "box_height_pt": round(uh_pt, 1),
                        "detail": (
                            f"P{pnum:02d} {nm} 预计排版高度 {total_h_raw_pt:.0f}pt > 框高 {uh_pt:.0f}pt"
                            f"（可能触底或溢出：'{full_txt[:22]}'）"
                        ),
                    })
                elif total_h_safe_pt > uh_pt * 1.08 and (total_h_safe_pt - uh_pt) > 6.0:
                    warnings.append({
                        "slide": f"P{pnum:02d}",
                        "severity": "NEAR_EDGE",
                        "kind": "HEIGHT_NEAR_OVERFLOW",
                        "target": nm or f"shape#{box_count}",
                        "est_height_pt": round(total_h_safe_pt, 1),
                        "box_height_pt": round(uh_pt, 1),
                        "detail": (
                            f"P{pnum:02d} {nm} 在{int(safety_margin*100)}%余量下预计高度 {total_h_safe_pt:.0f}pt > 框高 {uh_pt:.0f}pt"
                            f"（接近触底：'{full_txt[:22]}'）"
                        ),
                    })

            # 2. Inspect native tables (<a:tbl>) for cell line wrapping
            for tbl_idx, tbl in enumerate(sroot.findall(f".//{A}tbl")):
                grid_cols = [int(gc.get("w", 0)) / EMU_PER_IN for gc in tbl.findall(f".//{A}gridCol")]
                for r_idx, tr in enumerate(tbl.findall(f"{A}tr")):
                    row_h_in = int(tr.get("h", 0)) / EMU_PER_IN
                    c_cursor = 0
                    for tc in tr.findall(f"{A}tc"):
                        if tc.get("hMerge") == "1":
                            c_cursor += 1
                            continue
                        span = int(tc.get("gridSpan", "1"))
                        col_w_in = sum(grid_cols[c_cursor:c_cursor + span]) if c_cursor < len(grid_cols) else 1.5
                        c_cursor += span
                        txBody = tc.find(f"{A}txBody")
                        if txBody is None:
                            continue
                        cell_txt = "".join(t.text or "" for t in txBody.findall(f".//{A}t")).strip()
                        if not cell_txt:
                            continue
                        cell_count += 1
                        tcPr = tc.find(f"{A}tcPr")
                        mar_l = int(tcPr.get("marL", "73152")) / EMU_PER_IN if (tcPr is not None and tcPr.get("marL")) else 0.08
                        mar_r = int(tcPr.get("marR", "73152")) / EMU_PER_IN if (tcPr is not None and tcPr.get("marR")) else 0.08
                        mar_t = int(tcPr.get("marT", "54864")) / EMU_PER_IN if (tcPr is not None and tcPr.get("marT")) else 0.06
                        mar_b = int(tcPr.get("marB", "54864")) / EMU_PER_IN if (tcPr is not None and tcPr.get("marB")) else 0.06
                        raw_cell_w_pt = max(14.0, (col_w_in - mar_l - mar_r) * 72.0)
                        safe_cell_w_pt = raw_cell_w_pt * (1.0 - safety_margin)

                        for p_el in txBody.findall(f"{A}p"):
                            runs_data = extract_para_runs(p_el, minor_font, 12.0, r_idx == 0, major_font, minor_font)
                            if not runs_data:
                                continue
                            max_font_pt = max(r[2] for r in runs_data)
                            toks = tokenize_runs(runs_data, metrics)
                            raw_w = simulate_wrap(toks, raw_cell_w_pt)
                            safe_w = simulate_wrap(toks, safe_cell_w_pt)
                            est_h_in = (len(raw_w) * max_font_pt * 1.18) / 72.0 + mar_t + mar_b
                            est_safe_h_in = (len(safe_w) * max_font_pt * 1.18) / 72.0 + mar_t + mar_b
                            if len(raw_w) >= 2 and (est_h_in > row_h_in or row_h_in < 0.72 or raw_w[-1][2] <= 2.45):
                                warnings.append({
                                    "slide": f"P{pnum:02d}",
                                    "severity": "HIGH",
                                    "kind": "TABLE_CELL_WRAP",
                                    "target": f"Table#{tbl_idx+1}[R{r_idx+1}C{c_cursor}]",
                                    "lines": len(raw_w),
                                    "text": cell_txt,
                                    "last_line": raw_w[-1][0],
                                    "est_height_in": round(est_h_in, 2),
                                    "row_height_in": round(row_h_in, 2),
                                    "detail": (
                                        f"P{pnum:02d} 表格第{r_idx+1}行第{c_cursor}列实际净宽下折成{len(raw_w)}行"
                                        f"（估算需高 {est_h_in:.2f}in vs 行高 {row_h_in:.2f}in，末行 '{raw_w[-1][0]}'，原文 '{cell_txt}'），建议精简或放宽列宽/行高"
                                    ),
                                })
                            elif len(raw_w) == 1 and len(safe_w) >= 2 and (est_safe_h_in > row_h_in or row_h_in < 0.72):
                                util_pct = round(raw_w[0][1] / raw_cell_w_pt * 100.0, 1)
                                warnings.append({
                                    "slide": f"P{pnum:02d}",
                                    "severity": "NEAR_EDGE",
                                    "kind": "TABLE_CELL_NEAR_WRAP",
                                    "target": f"Table#{tbl_idx+1}[R{r_idx+1}C{c_cursor}]",
                                    "utilization_pct": util_pct,
                                    "text": cell_txt,
                                    "detail": (
                                        f"P{pnum:02d} 表格第{r_idx+1}行第{c_cursor}列宽占用 {util_pct}%（原文 '{cell_txt}'），"
                                        f"跨平台可能折行，建议预留余量"
                                    ),
                                })

    elapsed_ms = (time.perf_counter() - t0) * 1000.0
    high_cnt = sum(1 for w in warnings if w.get("severity") == "HIGH")
    near_cnt = sum(1 for w in warnings if w.get("severity") == "NEAR_EDGE")
    return {
        "pptx_path": os.path.abspath(pptx_path),
        "safety_margin": safety_margin,
        "elapsed_ms": round(elapsed_ms, 1),
        "boxes_checked": box_count,
        "table_cells_checked": cell_count,
        "warning_count": len(warnings),
        "high_count": high_cnt,
        "near_edge_count": near_cnt,
        "warnings": warnings,
    }


def main():
    parser = argparse.ArgumentParser(description="Fast CJK/Latin line-wrap & orphan pre-warning checker (5-8% safety margin).")
    parser.add_argument("pptx_path", help="Target PPTX file to preflight")
    parser.add_argument("--safety-margin", type=float, default=0.06, help="Width safety margin ratio (default 0.06 = 6%%; recommended 0.05-0.08)")
    parser.add_argument("--json", dest="json_out", help="Optional JSON output path")
    parser.add_argument("--strict", action="store_true", help="Exit with code 1 if any HIGH-severity preflight warnings are found")
    args = parser.parse_args()

    res = preflight_pptx(args.pptx_path, safety_margin=args.safety_margin)
    print(
        f"=== Layout Preflight Summary (margin={int(res['safety_margin']*100)}%, "
        f"{res['elapsed_ms']}ms, {res['boxes_checked']} boxes, {res['table_cells_checked']} cells) ==="
    )
    print(f"Warnings: {res['warning_count']} (HIGH={res['high_count']}, NEAR_EDGE={res['near_edge_count']})")
    for w in res["warnings"]:
        print(f"  [{w['severity']}:{w['kind']}] {w['detail']}")

    if args.json_out:
        os.makedirs(os.path.dirname(os.path.abspath(args.json_out)), exist_ok=True)
        with open(args.json_out, "w", encoding="utf-8") as fh:
            json.dump(res, fh, ensure_ascii=False, indent=2)
        print(f"Wrote preflight JSON: {args.json_out}")

    if args.strict and res["high_count"] > 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
