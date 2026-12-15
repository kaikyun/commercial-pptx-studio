#!/usr/bin/env python3
"""
Stage 0 Read-Only Environment & Font Health Check for commercial-pptx-studio.
Checks Node.js, pptxgenjs (auto-resolving skill-local node_modules, CWD, and NODE_PATH),
Python packages (auto-checking current interpreter and skill-local .venv/bin/python),
LibreOffice, Poppler, Fontconfig, Source Han fonts, and bundled OOXML engine.
"""

import argparse
import importlib
import json
import os
import shutil
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parent.parent
STATE_FILE = SKILL_DIR / ".local" / "user_profile.json"
REQUIRED_PY_PKGS = [
    ("lxml", "lxml"),
    ("Pillow", "PIL"),
    ("python-pptx", "pptx"),
    ("defusedxml", "defusedxml"),
]


def load_user_state():
    if not STATE_FILE.exists():
        return {"schema_version": 1, "env_check": {"completed": False}, "copyright": {"configured": False}}
    try:
        data = json.loads(STATE_FILE.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return data
    except Exception:
        pass
    return {"schema_version": 1, "env_check": {"completed": False}, "copyright": {"configured": False}}


def persist_env_ready(summary):
    state = load_user_state()
    state["schema_version"] = 1
    state.setdefault("copyright", {"configured": False})
    state["env_check"] = {
        "completed": True,
        "result": "READY",
        "checked_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "summary": summary,
    }
    STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def which_any(candidates):
    for c in candidates:
        if os.path.isabs(c) and os.path.exists(c):
            return c
        found = shutil.which(c)
        if found:
            return found
    return None


def check_py_interpreter(python_exe):
    code = (
        "import importlib, json; "
        "pkgs = [('lxml','lxml'),('Pillow','PIL'),('python-pptx','pptx'),('defusedxml','defusedxml')]; "
        "res = {}; "
        "\nfor label, mod in pkgs:\n"
        "  try:\n"
        "    m = importlib.import_module(mod)\n"
        "    res[label] = getattr(m, '__version__', 'installed')\n"
        "  except ImportError:\n"
        "    res[label] = None\n"
        "print(json.dumps(res))"
    )
    proc = subprocess.run([str(python_exe), "-c", code], capture_output=True, text=True)
    if proc.returncode != 0:
        return None
    import json
    return json.loads(proc.stdout.strip())


def main():
    parser = argparse.ArgumentParser(description="One-time environment & font check for commercial-pptx-studio.")
    parser.add_argument("--force", action="store_true", help="Force re-running environment check even if already verified")
    args = parser.parse_args()

    if not args.force:
        state = load_user_state()
        env_info = state.get("env_check", {})
        if env_info.get("completed") and env_info.get("result") == "READY":
            checked_at = env_info.get("checked_at", "previous run")
            print("=== commercial-pptx-studio Environment Check ===")
            print(f"[SKIP] Already verified on {checked_at} ({STATE_FILE}). Pass --force to re-check.")
            print("Result: READY")
            sys.exit(0)

    print("=== commercial-pptx-studio Environment Check ===")
    ok = True
    summary = {}

    # 1. Node.js
    node = which_any(["/opt/homebrew/bin/node", "/usr/local/bin/node", "node"])
    if node:
        ver = subprocess.check_output([node, "-v"], text=True).strip()
        print(f"[PASS] Node.js: {node} ({ver})")
    else:
        print("[FAIL] Node.js not found")
        ok = False

    # 2. pptxgenjs (check skill-local node_modules, CWD/node_modules, and NODE_PATH)
    pptxgen_ok = False
    if node:
        env = os.environ.copy()
        search_paths = []
        skill_nm = SKILL_DIR / "node_modules"
        cwd_nm = Path.cwd() / "node_modules"
        for p in (skill_nm, cwd_nm):
            if p.is_dir():
                search_paths.append(str(p))
        if env.get("NODE_PATH"):
            search_paths.append(env["NODE_PATH"])
        if search_paths:
            env["NODE_PATH"] = os.pathsep.join(search_paths)

        res = subprocess.run(
            [
                node,
                "-e",
                (
                    "const fs=require('fs'),p=require('path');"
                    "const r=require.resolve('pptxgenjs');"
                    "let d=p.dirname(r),ver='installed';"
                    "while(d!==p.dirname(d)){"
                    "const pj=p.join(d,'package.json');"
                    "if(fs.existsSync(pj)){ver=JSON.parse(fs.readFileSync(pj,'utf8')).version;break;}"
                    "d=p.dirname(d);}"
                    "console.log(ver+'|'+d);"
                ),
            ],
            capture_output=True,
            text=True,
            env=env,
        )
        if res.returncode == 0 and "|" in res.stdout:
            ver, resolved_dir = res.stdout.strip().split("|", 1)
            print(f"[PASS] pptxgenjs: v{ver} ({resolved_dir})")
            pptxgen_ok = True
    if not pptxgen_ok:
        print("[FAIL] pptxgenjs not resolvable (install into workspace or skill node_modules)")
        ok = False

    # 3. Python packages (check current interpreter first, then fallback to skill-local .venv)
    print(f"[INFO] Current Python: {sys.executable} ({sys.version.split()[0]})")
    current_missing = []
    for pkg, mod in REQUIRED_PY_PKGS:
        try:
            importlib.import_module(mod)
        except ImportError:
            current_missing.append(pkg)

    skill_venv_py = SKILL_DIR / ".venv" / "bin" / "python"
    if not current_missing:
        for pkg, _ in REQUIRED_PY_PKGS:
            print(f"[PASS] Python package: {pkg} (current interpreter)")
        print(f"[INFO] Recommended Python: {sys.executable}")
    elif skill_venv_py.exists():
        venv_res = check_py_interpreter(skill_venv_py)
        if venv_res and all(venv_res.get(pkg) for pkg, _ in REQUIRED_PY_PKGS):
            for pkg, _ in REQUIRED_PY_PKGS:
                print(f"[PASS] Python package: {pkg} v{venv_res[pkg]} (via skill .venv)")
            print(f"[INFO] Recommended Python: {skill_venv_py}")
        else:
            missing_v = [pkg for pkg, _ in REQUIRED_PY_PKGS if not (venv_res or {}).get(pkg)]
            print(f"[FAIL] Python packages missing in both current Python and skill .venv: {', '.join(missing_v)}")
            ok = False
    else:
        for pkg in current_missing:
            print(f"[FAIL] Python package missing: {pkg}")
        ok = False

    # 4. LibreOffice & Poppler
    soffice = which_any(["/opt/homebrew/bin/soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice", "soffice"])
    print(f"[{'PASS' if soffice else 'FAIL'}] LibreOffice soffice: {soffice or 'NOT FOUND'}")
    if not soffice:
        ok = False

    for tool in ("pdftoppm", "pdffonts"):
        p = which_any([f"/opt/homebrew/bin/{tool}", f"/usr/local/bin/{tool}", tool])
        print(f"[{'PASS' if p else 'FAIL'}] Poppler {tool}: {p or 'NOT FOUND'}")
        if not p:
            ok = False

    # 5. Homebrew Fontconfig (critical on Apple Silicon macOS)
    fc_conf = "/opt/homebrew/etc/fonts/fonts.conf"
    if os.path.exists(fc_conf):
        print(f"[PASS] Homebrew Fontconfig: {fc_conf}")
    else:
        print(f"[WARN] {fc_conf} not found (on non-Apple-Silicon systems verify system fontconfig)")

    # 6. macOS CoreText font registration for Source Han Serif CN & Source Han Sans CN (+ optional OSS fonts)
    if sys.platform == "darwin" and shutil.which("atsutil"):
        res = subprocess.run(["atsutil", "fonts", "-list"], capture_output=True, text=True)
        out = res.stdout or ""
        for fname in ("Source Han Sans CN", "Source Han Serif CN"):
            present = fname in out
            print(f"[{'PASS' if present else 'WARN'}] macOS Font registered: {fname}")
        for opt_font in ("Maple Mono CN", "Mona Sans", "Departure Mono"):
            present = opt_font in out
            print(f"[{'PASS' if present else 'INFO'}] Optional OSS Font registered: {opt_font}")

    # 7. Bundled OOXML engine & polish_ooxml.py
    scripts_dir = Path(__file__).resolve().parent
    engine_dir = scripts_dir / "ooxml_engine"
    val_py = engine_dir / "office" / "validate.py"
    polish_py = scripts_dir / "polish_ooxml.py"
    if val_py.exists() and polish_py.exists():
        print(f"[PASS] Bundled OOXML validator & polish engine: {engine_dir}")
    else:
        print(f"[FAIL] Bundled OOXML engine incomplete at {engine_dir}")
        ok = False

    print("Result:", "READY" if ok else "MISSING REQUIRED PREREQUISITES")
    if ok:
        summary["node"] = node
        summary["soffice"] = soffice
        summary["recommended_python"] = str(skill_venv_py if (current_missing and skill_venv_py.exists()) else sys.executable)
        try:
            persist_env_ready(summary)
            print(f"[INFO] Saved one-time env_check state to {STATE_FILE} (subsequent runs will skip re-checking).")
        except OSError as exc:
            print(f"[WARN] Could not persist env_check state to {STATE_FILE}: {exc}")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
