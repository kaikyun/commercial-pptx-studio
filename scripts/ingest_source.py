#!/usr/bin/env python3
"""
Unified Local Source Document Ingestion to Markdown Brief for commercial-pptx-studio.

Converts client/reference source documents into a clean Markdown brief ready for Stage 2/3
outline & draft generation — using ZERO AGPL dependencies and ZERO external cloud calls.

Supported inputs (single file or directory):
  - .md / .txt  : Direct UTF-8 read
  - .docx       : Pure OOXML ZIP/XML parsing (headings, paragraphs, tables)
  - .xlsx       : Pure OOXML ZIP/XML parsing (sharedStrings + worksheets -> Markdown tables)
  - .csv        : Python stdlib csv -> Markdown table
  - .pptx       : Pure OOXML ZIP/XML parsing (per-slide text, tables, and Speaker Notes)
  - .pdf        : Poppler `pdftotext` (Apache/GPL CLI already installed locally; no AGPL PyMuPDF)

Usage:
  python ingest_source.py <file_or_dir> [--out source_brief.md] [--max-chars 60000]
"""

import argparse
import csv
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from lxml import etree

SUPPORTED_EXTS = {".md", ".txt", ".docx", ".xlsx", ".csv", ".pptx", ".pdf"}

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
S_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
W = f"{{{W_NS}}}"
A = f"{{{A_NS}}}"
P = f"{{{P_NS}}}"
S = f"{{{S_NS}}}"


def _md_table(rows):
    if not rows:
        return ""
    col_cnt = max(len(r) for r in rows)
    norm = [r + [""] * (col_cnt - len(r)) for r in rows]
    clean = [[cell.replace("\n", " ").replace("|", "\\|").strip() for cell in r] for r in norm]
    header = "| " + " | ".join(clean[0]) + " |"
    sep = "| " + " | ".join(["---"] * col_cnt) + " |"
    body = ["| " + " | ".join(r) + " |" for r in clean[1:]]
    return "\n".join([header, sep] + body)


def parse_text(path):
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        return f.read().strip()


def parse_csv(path, max_rows=200):
    rows = []
    truncated = False
    with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
        reader = csv.reader(f)
        for idx, row in enumerate(reader):
            if idx >= max_rows:
                truncated = True
                break
            if any(c.strip() for c in row):
                rows.append(row)
    md = _md_table(rows)
    if truncated:
        md += f"\n\n> [已截断：CSV 行数超过上限 {max_rows} 行]"
    return md, (f"CSV exceeded max_rows={max_rows}" if truncated else None)


def parse_docx(path):
    blocks = []
    with zipfile.ZipFile(path, "r") as z:
        if "word/document.xml" not in z.namelist():
            return ""
        root = etree.fromstring(z.read("word/document.xml"))
        body = root.find(f"{W}body")
        if body is None:
            return ""
        for child in body:
            lname = etree.QName(child).localname
            if lname == "p":
                txt = "".join(t.text or "" for t in child.findall(f".//{W}t")).strip()
                if not txt:
                    continue
                pstyle = child.find(f"{W}pPr/{W}pStyle")
                sval = pstyle.get(f"{W}val", "") if pstyle is not None else ""
                m = re.match(r"^(?:Heading|标题)(\d)$", sval, re.IGNORECASE)
                if m:
                    lvl = min(6, max(1, int(m.group(1))))
                    blocks.append(f"{'#' * lvl} {txt}")
                else:
                    blocks.append(txt)
            elif lname == "tbl":
                rows = []
                for tr in child.findall(f"{W}tr"):
                    row = []
                    for tc in tr.findall(f"{W}tc"):
                        cell_txt = " ".join(
                            "".join(t.text or "" for t in p.findall(f".//{W}t")).strip()
                            for p in tc.findall(f"{W}p")
                        ).strip()
                        row.append(cell_txt)
                    if any(row):
                        rows.append(row)
                if rows:
                    blocks.append(_md_table(rows))
    return "\n\n".join(blocks)


def _col_letters_to_idx(ref):
    m = re.match(r"^([A-Z]+)", ref or "")
    if not m:
        return 0
    idx = 0
    for ch in m.group(1):
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def parse_xlsx(path, max_rows_per_sheet=150):
    sections = []
    trunc_notes = []
    with zipfile.ZipFile(path, "r") as z:
        names = z.namelist()
        shared = []
        if "xl/sharedStrings.xml" in names:
            sroot = etree.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sroot.findall(f"{S}si"):
                shared.append("".join(t.text or "" for t in si.findall(f".//{S}t")))

        sheet_names = {}
        if "xl/workbook.xml" in names:
            wroot = etree.fromstring(z.read("xl/workbook.xml"))
            for idx, sh in enumerate(wroot.findall(f".//{S}sheet"), 1):
                sheet_names[f"xl/worksheets/sheet{idx}.xml"] = sh.get("name", f"Sheet{idx}")

        sheets = sorted(
            [n for n in names if re.match(r"^xl/worksheets/sheet\d+\.xml$", n)],
            key=lambda s: int(re.search(r"sheet(\d+)", s).group(1)),
        )
        for sh in sheets:
            sh_root = etree.fromstring(z.read(sh))
            rows = []
            sh_truncated = False
            for r_idx, row_el in enumerate(sh_root.findall(f".//{S}sheetData/{S}row")):
                if r_idx >= max_rows_per_sheet:
                    sh_truncated = True
                    break
                cells = {}
                max_c = 0
                for c_el in row_el.findall(f"{S}c"):
                    col_i = _col_letters_to_idx(c_el.get("r", ""))
                    max_c = max(max_c, col_i)
                    ctype = c_el.get("t", "")
                    v_el = c_el.find(f"{S}v")
                    val = ""
                    if ctype == "s" and v_el is not None and v_el.text is not None:
                        si = int(v_el.text)
                        val = shared[si] if 0 <= si < len(shared) else ""
                    elif ctype == "inlineStr":
                        val = "".join(t.text or "" for t in c_el.findall(f".//{S}t"))
                    elif v_el is not None and v_el.text is not None:
                        val = v_el.text
                    cells[col_i] = val.strip()
                row_vals = [cells.get(i, "") for i in range(max_c + 1)]
                if any(row_vals):
                    rows.append(row_vals)
            if rows:
                sname = sheet_names.get(sh, os.path.basename(sh))
                sec = f"### 工作表：{sname}\n\n{_md_table(rows)}"
                if sh_truncated:
                    sec += f"\n\n> [已截断：工作表「{sname}」行数超过上限 {max_rows_per_sheet} 行]"
                    trunc_notes.append(f"sheet '{sname}' exceeded max_rows_per_sheet={max_rows_per_sheet}")
                sections.append(sec)
    return "\n\n".join(sections), trunc_notes


def parse_pptx(path):
    slides_out = []
    with zipfile.ZipFile(path, "r") as z:
        names = z.namelist()
        slide_files = sorted(
            [n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
            key=lambda s: int(re.search(r"slide(\d+)", s).group(1)),
        )
        for idx, sf in enumerate(slide_files, 1):
            sroot = etree.fromstring(z.read(sf))
            parts = [f"### Slide {idx}"]
            skip_ph_types = {"sldNum", "dt", "ftr", "hdr"}
            for sp in sroot.findall(f".//{P}spTree/{P}sp"):
                ph = sp.find(f".//{P}ph")
                if ph is not None and (ph.get("type") or "") in skip_ph_types:
                    continue
                paras = []
                for p in sp.findall(f".//{A}p"):
                    line = "".join(t.text or "" for t in p.findall(f".//{A}t")).strip()
                    if line:
                        paras.append(line)
                if paras:
                    parts.append("\n".join(paras))
            for tbl in sroot.findall(f".//{A}tbl"):
                rows = []
                for tr in tbl.findall(f"{A}tr"):
                    rows.append(["".join(t.text or "" for t in tc.findall(f".//{A}t")).strip() for tc in tr.findall(f"{A}tc")])
                if rows:
                    parts.append(_md_table(rows))
            # Check notesSlide via slide rels (filter out sldNum/dt/ftr/hdr placeholders)
            rel_path = sf.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            if rel_path in names:
                rroot = etree.fromstring(z.read(rel_path))
                for rel in rroot:
                    if "notesSlide" in (rel.get("Type") or ""):
                        ntarget = rel.get("Target", "").replace("../", "ppt/")
                        if ntarget in names:
                            nroot = etree.fromstring(z.read(ntarget))
                            nparas = []
                            for nsp in nroot.findall(f".//{P}spTree/{P}sp"):
                                nph = nsp.find(f".//{P}ph")
                                if nph is not None and (nph.get("type") or "") in skip_ph_types:
                                    continue
                                for p in nsp.findall(f".//{A}p"):
                                    line = "".join(t.text or "" for t in p.findall(f".//{A}t")).strip()
                                    if line:
                                        nparas.append(line)
                            ntxt = "\n".join(nparas)
                            if ntxt:
                                parts.append(f"> 演讲者备注：{ntxt}")
            slides_out.append("\n\n".join(parts))
    return "\n\n---\n\n".join(slides_out)


def parse_pdf(path):
    pdftotext = shutil.which("pdftotext") or ("/opt/homebrew/bin/pdftotext" if os.path.exists("/opt/homebrew/bin/pdftotext") else None)
    if not pdftotext:
        raise RuntimeError("Poppler `pdftotext` not found. Install poppler (`brew install poppler`) to ingest PDFs.")
    res = subprocess.run([pdftotext, "-layout", path, "-"], capture_output=True, text=True)
    if res.returncode != 0:
        raise RuntimeError(f"pdftotext failed on {path}: {res.stderr.strip()}")
    return re.sub(r"\n{3,}", "\n\n", res.stdout).strip()


def ingest_file(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".md", ".txt"):
        return parse_text(path), []
    if ext == ".csv":
        md, note = parse_csv(path)
        return md, ([note] if note else [])
    if ext == ".docx":
        return parse_docx(path), []
    if ext == ".xlsx":
        return parse_xlsx(path)
    if ext == ".pptx":
        return parse_pptx(path), []
    if ext == ".pdf":
        return parse_pdf(path), []
    raise ValueError(f"Unsupported file type: {ext}")


def collect_targets(input_path):
    if os.path.isfile(input_path):
        return [input_path]
    if os.path.isdir(input_path):
        found = []
        for root_dir, _, files in os.walk(input_path):
            for fn in sorted(files):
                if fn.startswith(".") or fn.startswith("~$"):
                    continue
                if os.path.splitext(fn)[1].lower() in SUPPORTED_EXTS:
                    found.append(os.path.join(root_dir, fn))
        return found
    raise FileNotFoundError(f"Input not found: {input_path}")


def main():
    parser = argparse.ArgumentParser(description="Ingest local source documents (.md/.txt/.docx/.xlsx/.csv/.pptx/.pdf) to Markdown.")
    parser.add_argument("input_path", help="Source file or directory")
    parser.add_argument("--out", help="Output Markdown path (prints to stdout if omitted)")
    parser.add_argument("--max-chars", type=int, default=60000, help="Truncate combined output beyond N characters")
    parser.add_argument("--status-json", help="Optional path to write machine-readable ingestion status JSON")
    parser.add_argument(
        "--allow-partial",
        action="store_true",
        help="Exit 0 even when truncation or parse failures occur (default: exit non-zero to prevent silent partial briefs)",
    )
    args = parser.parse_args()

    targets = collect_targets(args.input_path)
    if not targets:
        print(f"No supported source files found under {args.input_path}", file=sys.stderr)
        sys.exit(1)

    sections = [
        "# 源文档提炼底稿（Source Brief）",
        "",
        f"- **来源路径**：`{os.path.abspath(args.input_path)}`",
        f"- **已解析文件数**：{len(targets)}",
        "",
    ]
    failed_files = []
    truncated_items = []
    for path in targets:
        rel = os.path.basename(path)
        try:
            content, truncs = ingest_file(path)
            for t in truncs:
                truncated_items.append({"file": rel, "reason": t})
        except Exception as exc:
            content = f"> [解析失败] `{rel}`：{exc}"
            failed_files.append({"file": rel, "error": str(exc)})
        sections.append(f"## 来源文件：{rel}\n\n{content}\n")

    full_md = "\n".join(sections).strip() + "\n"
    orig_len = len(full_md)
    if orig_len > args.max_chars:
        truncated_items.append({
            "file": "__combined__",
            "reason": f"combined output {orig_len} chars exceeded --max-chars {args.max_chars}",
        })
        full_md = full_md[: args.max_chars] + f"\n\n> [已截断：原文共 {orig_len} 字符，超出 `--max-chars {args.max_chars}` 上限]\n"

    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(full_md)
        print(f"Ingested {len(targets)} file(s) -> {args.out} ({len(full_md)} chars)")
    else:
        print(full_md)

    status = {
        "complete": len(failed_files) == 0 and len(truncated_items) == 0,
        "total_files": len(targets),
        "failed_files": failed_files,
        "truncated_items": truncated_items,
        "output_chars": len(full_md),
        "original_chars": orig_len,
    }
    if args.status_json:
        os.makedirs(os.path.dirname(os.path.abspath(args.status_json)), exist_ok=True)
        with open(args.status_json, "w", encoding="utf-8") as sf:
            json.dump(status, sf, ensure_ascii=False, indent=2)

    if failed_files:
        print(
            f"ERROR: {len(failed_files)} file(s) failed to parse: "
            + ", ".join(f["file"] for f in failed_files),
            file=sys.stderr,
        )
    if truncated_items:
        print(
            f"WARNING: {len(truncated_items)} truncation(s) occurred: "
            + "; ".join(f"{t['file']} ({t['reason']})" for t in truncated_items),
            file=sys.stderr,
        )

    if not args.allow_partial:
        if failed_files:
            sys.exit(2)
        if truncated_items:
            sys.exit(3)


if __name__ == "__main__":
    main()
