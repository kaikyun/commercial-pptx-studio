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
    "奶油马卡龙": {
        "scheme_name": "CreamMacaron",
        "colors": {
            "lt1": "FFFBF5", "dk1": "3B2F2F", "dk2": "4A3933", "lt2": "FDF1E6",
            "accent1": "3D5E51", "accent2": "BA4232", "accent3": "6B5C54", "accent4": "EAD7C7",
            "accent5": "1E6E58", "accent6": "B83345", "hlink": "BA4232", "folHlink": "6B5C54",
        },
    },
    "晴空樱花": {
        "scheme_name": "SakuraSoda",
        "colors": {
            "lt1": "F8FBFF", "dk1": "263248", "dk2": "2C3E66", "lt2": "FDEFF4",
            "accent1": "2866A8", "accent2": "BE3262", "accent3": "536278", "accent4": "DFCED9",
            "accent5": "166E58", "accent6": "B82E4D", "hlink": "2866A8", "folHlink": "536278",
        },
    },
    "暖橘元气": {
        "scheme_name": "SunnyTangerine",
        "colors": {
            "lt1": "FFFDFA", "dk1": "2E2620", "dk2": "3D2E22", "lt2": "FFF3DF",
            "accent1": "216662", "accent2": "B84B0E", "accent3": "66574C", "accent4": "ECD6B8",
            "accent5": "1A6E4D", "accent6": "B52F2F", "hlink": "B84B0E", "folHlink": "66574C",
        },
    },
    "Flexoki暖纸": {
        "scheme_name": "FlexokiPaperInk",
        "colors": {
            "lt1": "FFFCF0", "dk1": "100F0F", "dk2": "1C1B1A", "lt2": "F2F0E5",
            "accent1": "205EA6", "accent2": "BC5215", "accent3": "575653", "accent4": "CECDC3",
            "accent5": "536907", "accent6": "AF3029", "hlink": "205EA6", "folHlink": "575653",
        },
    },
    "Flexoki暗夜": {
        "scheme_name": "FlexokiNightInk",
        "colors": {
            "lt1": "100F0F", "dk1": "FFFCF0", "dk2": "1C1B1A", "lt2": "282726",
            "accent1": "66A0C8", "accent2": "DA702C", "accent3": "9F9D96", "accent4": "403E3C",
            "accent5": "879A39", "accent6": "E8705F", "hlink": "66A0C8", "folHlink": "9F9D96",
        },
    },
}


def build_target_name(src_base, skin_label):
    m = re.match(r"^(.*?)(?:_[^_]+)?(_v\d+)$", src_base)
    if m:
        prefix, ver = m.group(1), m.group(2)
        return f"{prefix}_{skin_label}{ver}.pptx"
    return f"{src_base}_{skin_label}.pptx"


def apply_skins(src_pptx, out_dir, skins_dict, overwrite=False):
    os.makedirs(out_dir, exist_ok=True)
    src_base = os.path.basename(src_pptx).replace(".pptx", "")
    # Pre-check all target paths before writing anything so partial runs or self-truncation cannot occur.
    src_real = os.path.realpath(src_pptx)
    planned = []
    for label, cfg in skins_dict.items():
        target_name = build_target_name(src_base, label)
        out_path = os.path.join(out_dir, target_name)
        if os.path.realpath(out_path) == src_real:
            raise FileExistsError(
                f"Refusing to overwrite source PPTX in place: {out_path} "
                f"(choose a different out_dir or skin label)"
            )
        if os.path.exists(out_path) and not overwrite:
            raise FileExistsError(
                f"Refusing to overwrite existing skin file: {out_path} "
                f"(bump source version or pass --overwrite explicitly)"
            )
        planned.append((label, cfg, target_name, out_path))

    for label, cfg, target_name, out_path in planned:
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
    parser.add_argument("--overwrite", action="store_true", help="Allow overwriting existing output files (disabled by default to protect version history)")
    args = parser.parse_args()

    pool = json.load(open(args.skins_json, encoding="utf-8")) if args.skins_json else DEFAULT_SKINS
    if args.skins:
        requested = [k.strip() for k in args.skins.split(",") if k.strip()]
        unknown = [k for k in requested if k not in pool]
        if unknown:
            print(
                f"Error: unknown skin name(s): {', '.join(unknown)}. Available: {', '.join(pool.keys())}",
                file=sys.stderr,
            )
            sys.exit(2)
        selected = {k: pool[k] for k in requested}
    elif args.skins_json:
        selected = pool
    else:
        selected = {k: pool[k] for k in ("冷灰钴蓝", "深翠暖铜")}

    if not selected:
        print("Error: no skins selected to generate.", file=sys.stderr)
        sys.exit(2)

    try:
        apply_skins(args.src_pptx, args.out_dir, selected, overwrite=args.overwrite)
    except FileExistsError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
