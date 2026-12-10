#!/usr/bin/env python3
"""
Local persistent first-run state manager for commercial-pptx-studio.
Stores one-time environment check status and one-time copyright/license metadata
in <skill>/.local/user_profile.json (gitignored, never committed).

Subcommands:
  status
  set-copyright --author "<作者名/店铺名>" --year "<20XX>" --allow-client-delivery <true|false>
  render-copyright [--out <path>]
  render-third-party-notices [--out <path>]
  mark-env-ready [--summary-json '<json>']
  reset-env
  reset-copyright
"""

import argparse
import json
import sys
from datetime import datetime, timezone
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parent.parent
STATE_DIR = SKILL_DIR / ".local"
STATE_FILE = STATE_DIR / "user_profile.json"
ICONS_REGISTRY_FILE = SKILL_DIR / "registry" / "icons_custgeom.json"


def utc_now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def load_state() -> dict:
    if not STATE_FILE.exists():
        return {"schema_version": 1, "env_check": {"completed": False}, "copyright": {"configured": False}}
    try:
        data = json.loads(STATE_FILE.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            raise ValueError("state root is not a JSON object")
        data.setdefault("schema_version", 1)
        data.setdefault("env_check", {"completed": False})
        data.setdefault("copyright", {"configured": False})
        return data
    except Exception:
        return {"schema_version": 1, "env_check": {"completed": False}, "copyright": {"configured": False}}


def save_state(state: dict) -> None:
    STATE_DIR.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def pptx_contains_tabler_icons(pptx_path: str) -> bool:
    """Detect whether a compiled PPTX embeds ICON_* shapes on slides, layouts, or masters."""
    import zipfile

    p = Path(pptx_path)
    if not p.is_file():
        raise FileNotFoundError(f"PPTX not found: {pptx_path}")
    prefixes = (
        "ppt/slides/slide",
        "ppt/slideLayouts/slideLayout",
        "ppt/slideMasters/slideMaster",
    )
    with zipfile.ZipFile(p, "r") as zf:
        for name in zf.namelist():
            if name.endswith(".xml") and any(name.startswith(pref) for pref in prefixes):
                data = zf.read(name).decode("utf-8", errors="ignore")
                if 'name="ICON_' in data:
                    return True
    return False


def render_copyright_text(cfg: dict, include_third_party_icons: bool = False) -> str:
    author = cfg.get("author_or_shop", "[作者名/店铺名]").strip() or "[作者名/店铺名]"
    year = cfg.get("copyright_year", "20XX").strip() or "20XX"
    allow_client = bool(cfg.get("allow_client_delivery", False))

    buyer_can = [
        "- 在自己的工作汇报、所在单位的内部会议中使用并修改本模板；",
    ]
    if allow_client:
        buyer_can.append("- 在对客户的交付中使用修改后的成品。")
    else:
        buyer_can[0] = "- 在自己的工作汇报、所在单位的内部会议中使用并修改本模板。"

    lines = [
        "【版权声明与使用授权】",
        "",
        "1. 权属",
        f"本模板的版式设计、配色方案、文案与整体结构由 {author} 创作，© {year}，保留所有权利。",
        "购买获得的是使用许可，不是版权转让。",
        "",
        "2. 购买者可以",
        *buyer_can,
        "",
        "3. 购买者不可以",
        "- 转售、转赠、再分发本模板文件及其修改版；",
        "- 将本模板作为模板素材上架、出售，或上传到文档分享站和网盘公开分享；",
        "- 声称本模板的原创设计属于自己。",
        "",
        "4. 示例数据说明",
        "模板中的所有数据和公司名称均为虚构示例，不构成任何经营建议，使用前请替换为真实数据。",
    ]
    if include_third_party_icons:
        lines.extend([
            "",
            "5. 第三方开源素材许可声明",
            render_third_party_notices_text().strip(),
        ])
    else:
        lines.extend([
            "",
            "5. 配套字体说明",
            "推荐配套字体：思源宋体 CN / 思源黑体 CN（Adobe 官方静态版，SIL Open Font License 1.1 可商用，未内嵌于 PPTX，请按需从官方仓库安装）。",
        ])
    return "\n".join(lines) + "\n"


def render_third_party_notices_text() -> str:
    """Render mandatory verbatim third-party open-source notices (Tabler Icons MIT) for commercial delivery packs."""
    src = {}
    if ICONS_REGISTRY_FILE.exists():
        try:
            reg = json.loads(ICONS_REGISTRY_FILE.read_text(encoding="utf-8"))
            src = reg.get("source", {})
        except Exception:
            src = {}
    pkg = src.get("package", "@tabler/icons")
    ver = src.get("version", "3.56.0")
    repo = src.get("repository", "https://github.com/tabler/tabler-icons")
    lic_text = src.get("license_text") or (
        "MIT License\n\n"
        "Copyright (c) 2020-2026 Paweł Kuna\n\n"
        "Permission is hereby granted, free of charge, to any person obtaining a copy\n"
        "of this software and associated documentation files (the \"Software\"), to deal\n"
        "in the Software without restriction, including without limitation the rights\n"
        "to use, copy, modify, merge, publish, distribute, sublicense, and/or sell\n"
        "copies of the Software, and to permit persons to whom the Software is\n"
        "furnished to do so, subject to the following conditions:\n\n"
        "The above copyright notice and this permission notice shall be included in all\n"
        "copies or substantial portions of the Software.\n\n"
        "THE SOFTWARE IS PROVIDED \"AS IS\", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR\n"
        "IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,\n"
        "FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE\n"
        "AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER\n"
        "LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,\n"
        "OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE\n"
        "SOFTWARE."
    )
    lines = [
        "【第三方开源素材许可与版权声明】",
        "",
        f"本模板中嵌入的部分原生矢量图标路径由开源项目 {pkg} (v{ver}) 经离线轮廓化转换而来，",
        f"来源仓库：{repo}",
        "原项目采用 MIT License（允许商用与修改，但须在分发副本中保留下方版权与许可声明原文）：",
        "",
        "------------------------------------------------------------",
        lic_text.strip(),
        "------------------------------------------------------------",
        "",
        "推荐配套字体：思源宋体 CN / 思源黑体 CN（Adobe 官方静态版，SIL Open Font License 1.1 可商用，未内嵌于 PPTX，请按需从官方仓库安装）。",
        "（注：以上许可信息依据上游仓库 LICENSE 原文整理，仅供一般性合规参考，不构成法律意见。）",
    ]
    return "\n".join(lines) + "\n"


def parse_bool(val: str) -> bool:
    v = str(val).strip().lower()
    if v in ("true", "1", "yes", "y", "是", "保留"):
        return True
    if v in ("false", "0", "no", "n", "否", "不保留"):
        return False
    raise argparse.ArgumentTypeError(f"Invalid boolean value: {val!r} (use true/false)")


def cmd_status(_args) -> int:
    state = load_state()
    env = state.get("env_check", {})
    cp = state.get("copyright", {})
    out = {
        "state_file": str(STATE_FILE),
        "env_check_completed": bool(env.get("completed") and env.get("result") == "READY"),
        "env_checked_at": env.get("checked_at"),
        "copyright_configured": bool(cp.get("configured")),
        "copyright": {
            "author_or_shop": cp.get("author_or_shop"),
            "copyright_year": cp.get("copyright_year"),
            "allow_client_delivery": cp.get("allow_client_delivery"),
            "updated_at": cp.get("updated_at"),
        }
        if cp.get("configured")
        else None,
    }
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def cmd_set_copyright(args) -> int:
    author = args.author.strip()
    year = args.year.strip()
    if not author:
        print("Error: --author cannot be empty.", file=sys.stderr)
        return 2
    if not year:
        print("Error: --year cannot be empty.", file=sys.stderr)
        return 2
    state = load_state()
    state["copyright"] = {
        "configured": True,
        "author_or_shop": author,
        "copyright_year": year,
        "allow_client_delivery": args.allow_client_delivery,
        "updated_at": utc_now(),
    }
    save_state(state)
    print(f"Saved copyright settings to {STATE_FILE}\n")
    print(render_copyright_text(state["copyright"]))
    return 0


def cmd_render_copyright(args) -> int:
    state = load_state()
    cp = state.get("copyright", {})
    if not cp.get("configured"):
        print("Error: copyright settings not configured yet. Run set-copyright first.", file=sys.stderr)
        return 1
    if args.pptx:
        try:
            include_icons = pptx_contains_tabler_icons(args.pptx)
        except FileNotFoundError as exc:
            print(f"Error: {exc}", file=sys.stderr)
            return 2
    else:
        include_icons = bool(args.with_icons)
    text = render_copyright_text(cp, include_third_party_icons=include_icons)
    if args.out:
        out_path = Path(args.out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(text, encoding="utf-8")
        print(f"Rendered copyright notice (with_icons={include_icons}) to {out_path}")
    else:
        print(text, end="")
    return 0


def cmd_render_third_party_notices(args) -> int:
    text = render_third_party_notices_text()
    if args.out:
        out_path = Path(args.out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(text, encoding="utf-8")
        print(f"Rendered third-party open-source notices to {out_path}")
    else:
        print(text, end="")
    return 0


def cmd_mark_env_ready(args) -> int:
    state = load_state()
    summary = json.loads(args.summary_json) if args.summary_json else {}
    state["env_check"] = {
        "completed": True,
        "result": "READY",
        "checked_at": utc_now(),
        "summary": summary,
    }
    save_state(state)
    print(f"Marked env_check READY in {STATE_FILE}")
    return 0


def cmd_reset_env(_args) -> int:
    state = load_state()
    state["env_check"] = {"completed": False}
    save_state(state)
    print(f"Reset env_check status in {STATE_FILE}")
    return 0


def cmd_reset_copyright(_args) -> int:
    state = load_state()
    state["copyright"] = {"configured": False}
    save_state(state)
    print(f"Reset copyright settings in {STATE_FILE}")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Manage persistent first-run state for commercial-pptx-studio.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    sub.add_parser("status", help="Show current env_check and copyright persistence status")

    p_set = sub.add_parser("set-copyright", help="Persist one-time copyright & license settings")
    p_set.add_argument("--author", required=True, help="Author name or shop name ([作者名/店铺名])")
    p_set.add_argument("--year", required=True, help="Copyright year (e.g. 2026)")
    p_set.add_argument(
        "--allow-client-delivery",
        required=True,
        type=parse_bool,
        help="Whether to keep the optional client-delivery permission (true/false)",
    )

    p_ren = sub.add_parser("render-copyright", help="Render formatted copyright notice from saved profile")
    p_ren.add_argument("--out", help="Optional output file path")
    p_ren.add_argument("--pptx", help="Optional compiled PPTX path to auto-detect whether Tabler ICON_* shapes are embedded")
    p_ren.add_argument("--with-icons", dest="with_icons", action="store_true", default=False, help="Include Tabler Icons MIT third-party notice")
    p_ren.add_argument("--no-icons", dest="with_icons", action="store_false", help="Omit Tabler Icons MIT notice (default unless --pptx detects ICON_ shapes)")

    p_tpn = sub.add_parser("render-third-party-notices", help="Render mandatory verbatim Tabler Icons MIT notice for delivery packs")
    p_tpn.add_argument("--out", help="Optional output file path (e.g. 开源许可与第三方声明.txt)")

    p_env = sub.add_parser("mark-env-ready", help="Record successful first-run env check")
    p_env.add_argument("--summary-json", help="Optional JSON summary string")

    sub.add_parser("reset-env", help="Clear cached env_check flag to force re-check")
    sub.add_parser("reset-copyright", help="Clear saved copyright profile to re-enter")

    args = parser.parse_args()
    handlers = {
        "status": cmd_status,
        "set-copyright": cmd_set_copyright,
        "render-copyright": cmd_render_copyright,
        "render-third-party-notices": cmd_render_third_party_notices,
        "mark-env-ready": cmd_mark_env_ready,
        "reset-env": cmd_reset_env,
        "reset-copyright": cmd_reset_copyright,
    }
    return handlers[args.cmd](args)


if __name__ == "__main__":
    sys.exit(main())
