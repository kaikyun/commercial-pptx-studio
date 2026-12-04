#!/usr/bin/env python3
"""
Generic Multi-Skin Theme Generator for commercial-pptx-studio.
Derives commercial theme-skin variants from any 100%-schemeClr PPTX by mutating ONLY
ppt/theme/theme1.xml (color scheme) and docProps/core.xml (title).

Usage:
  python generate_theme_skins.py <src_pptx> <out_dir> [--skins-json custom_skins.json] [--skins 冷灰钴蓝,深翠暖铜]
"""

import argparse
import json
import os
import re
import sys
import zipfile
from lxml import etree

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
A = f"{{{A_NS}}}"

DEFAULT_SKINS = {
    "冷灰钴蓝": {
        "scheme_name": "GalleryColdCobalt",
        "colors": {
            "lt1": "F8F9FA", "dk1": "111318", "dk2": "141923", "lt2": "EBEEF2",
            "accent1": "1F2937", "accent2": "2563EB", "accent3": "525C68", "accent4": "BCC4CE",
            "accent5": "157347", "accent6": "B42318", "hlink": "1D4ED8", "folHlink": "525C68",
        },
    },
    "深翠暖铜": {
        "scheme_name": "BankerEmeraldBronze",
        "colors": {
            "lt1": "F7F8F6", "dk1": "141716", "dk2": "12372A", "lt2": "E9EDE8",
            "accent1": "12372A", "accent2": "9A6728", "accent3": "555E5A", "accent4": "B8C1BC",
            "accent5": "1F6E4A", "accent6": "9E2A2B", "hlink": "12372A", "folHlink": "555E5A",
        },
    },
    "暖纸朱砂": {
        "scheme_name": "SwissEditorialMagazine",
        "colors": {
            "lt1": "F6F3EC", "dk1": "1A1A1A", "dk2": "17243E", "lt2": "ECE7DC",
            "accent1": "17243E", "accent2": "E4572E", "accent3": "6B6B66", "accent4": "B9B4A8",
            "accent5": "2E7D5B", "accent6": "A4262C", "hlink": "17243E", "folHlink": "6B6B66",
        },
    },
    "克莱因蓝": {
        "scheme_name": "SwissKleinEditorial",
        "colors": {
            "lt1": "FAFAF8", "dk1": "0A0A0A", "dk2": "002FA7", "lt2": "F0F0EE",
            "accent1": "0A0A0A", "accent2": "002FA7", "accent3": "595959", "accent4": "D4D4D2",
            "accent5": "157347", "accent6": "C81E1E", "hlink": "002FA7", "folHlink": "595959",
        },
    },
    "咨询极简": {
        "scheme_name": "ConsultingExecutive",
        "colors": {
            "lt1": "FFFFFF", "dk1": "111827", "dk2": "0A2540", "lt2": "F1F5F9",
            "accent1": "0A2540", "accent2": "0066CC", "accent3": "4B5563", "accent4": "CBD5E1",
            "accent5": "15803D", "accent6": "B91C1C", "hlink": "0066CC", "folHlink": "4B5563",
        },
    },
}


def build_target_name(src_base, skin_label):
    m = re.match(r"^(.*?)(?:_[^_]+)?(_v\d+)$", src_base)
    if m:
        prefix, ver = m.group(1), m.group(2)
        return f"{prefix}_{skin_label}{ver}.pptx"
    return f"{src_base}_{skin_label}.pptx"


def apply_skins(src_pptx, out_dir, skins_dict):
    os.makedirs(out_dir, exist_ok=True)
    src_base = os.path.basename(src_pptx).replace(".pptx", "")
    for label, cfg in skins_dict.items():
        target_name = build_target_name(src_base, label)
        out_path = os.path.join(out_dir, target_name)
        with zipfile.ZipFile(src_pptx, "r") as zin, zipfile.ZipFile(
            out_path, "w", zipfile.ZIP_DEFLATED
        ) as zout:
            for item in zin.infolist():
                if item.is_dir():
                    continue
                data = zin.read(item.filename)
                if item.filename == "ppt/theme/theme1.xml":
                    root = etree.fromstring(data)
                    root.set("name", cfg["scheme_name"])
                    clr_scheme = root.find(f".//{A}clrScheme")
                    clr_scheme.set("name", cfg["scheme_name"])
                    for slot, hx in cfg["colors"].items():
                        node = clr_scheme.find(f"{A}{slot}")
                        if node is not None:
                            node.clear()
                            etree.SubElement(node, f"{A}srgbClr", val=hx.lstrip("#").upper())
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif item.filename == "docProps/core.xml":
                    txt = data.decode("utf-8", errors="replace")
                    txt = txt.replace(src_base, target_name.replace(".pptx", ""))
                    data = txt.encode("utf-8")
                zout.writestr(item.filename, data)
        print(f"Generated theme skin [{label}]: {out_path}")


def main():
    parser = argparse.ArgumentParser(description="Generate theme-skin variants from a schemeClr PPTX.")
    parser.add_argument("src_pptx", help="Source PPTX path")
    parser.add_argument("out_dir", help="Output directory")
    parser.add_argument("--skins-json", help="Optional JSON file defining custom skins")
    parser.add_argument("--skins", help="Comma-separated skin names to generate (default: 冷灰钴蓝,深翠暖铜)")
    args = parser.parse_args()

    pool = json.load(open(args.skins_json, encoding="utf-8")) if args.skins_json else DEFAULT_SKINS
    if args.skins:
        selected = {k.strip(): pool[k.strip()] for k in args.skins.split(",") if k.strip() in pool}
    elif args.skins_json:
        selected = pool
    else:
        selected = {k: pool[k] for k in ("冷灰钴蓝", "深翠暖铜")}
    apply_skins(args.src_pptx, args.out_dir, selected)


if __name__ == "__main__":
    main()
