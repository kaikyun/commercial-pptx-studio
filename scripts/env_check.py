#!/usr/bin/env python3
"""
Stage 0 Read-Only Environment & Font Health Check for commercial-pptx-studio.
Checks Node.js, pptxgenjs, Python packages, LibreOffice, Poppler, Fontconfig, and Source Han fonts.
"""

import importlib
import os
import shutil
import subprocess
import sys
from pathlib import Path


def which_any(candidates):
    for c in candidates:
        if os.path.isabs(c) and os.path.exists(c):
            return c
        found = shutil.which(c)
        if found:
            return found
    return None


def main():
    print("=== commercial-pptx-studio Environment Check ===")
    ok = True

    # 1. Node.js
    node = which_any(["/opt/homebrew/bin/node", "/usr/local/bin/node", "node"])
    if node:
        ver = subprocess.check_output([node, "-v"], text=True).strip()
        print(f"[PASS] Node.js: {node} ({ver})")
    else:
        print("[FAIL] Node.js not found")
        ok = False

    # 2. pptxgenjs (check NODE_PATH and CWD/node_modules)
    pptxgen_ok = False
    if node:
        env = os.environ.copy()
        cwd_nm = str(Path.cwd() / "node_modules")
        if os.path.isdir(cwd_nm):
            env["NODE_PATH"] = cwd_nm + (os.pathsep + env["NODE_PATH"] if env.get("NODE_PATH") else "")
        res = subprocess.run(
            [
                node,
                "-e",
                "const fs=require('fs'),p=require('path');const r=require.resolve('pptxgenjs');let d=p.dirname(r);while(d!==p.dirname(d)){const pj=p.join(d,'package.json');if(fs.existsSync(pj)){console.log(JSON.parse(fs.readFileSync(pj,'utf8')).version);process.exit(0);}d=p.dirname(d);}console.log('installed');",
            ],
            capture_output=True, text=True, env=env
        )
        if res.returncode == 0:
            print(f"[PASS] pptxgenjs: v{res.stdout.strip()}")
            pptxgen_ok = True
    if not pptxgen_ok:
        print("[WARN] pptxgenjs not resolvable in current workspace (run `npm install pptxgenjs` or set NODE_PATH)")

    # 3. Python packages
    print(f"[INFO] Python: {sys.executable} ({sys.version.split()[0]})")
    for pkg, mod in [("lxml", "lxml"), ("Pillow", "PIL"), ("python-pptx", "pptx")]:
        try:
            importlib.import_module(mod)
            print(f"[PASS] Python package: {pkg}")
        except ImportError:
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

    # 6. macOS CoreText font registration for Source Han Serif CN & Source Han Sans CN
    if sys.platform == "darwin" and shutil.which("atsutil"):
        res = subprocess.run(["atsutil", "fonts", "-list"], capture_output=True, text=True)
        out = res.stdout or ""
        for fname in ("Source Han Sans CN", "Source Han Serif CN"):
            present = fname in out
            print(f"[{'PASS' if present else 'WARN'}] macOS Font registered: {fname}")

    # 7. Bundled OOXML engine
    engine_dir = Path(__file__).resolve().parent / "ooxml_engine"
    val_py = engine_dir / "office" / "validate.py"
    theme_js = engine_dir / "apply_theme.js"
    if val_py.exists() and theme_js.exists():
        print(f"[PASS] Bundled OOXML engine: {engine_dir}")
    else:
        print(f"[FAIL] Bundled OOXML engine incomplete at {engine_dir}")
        ok = False

    print("Result:", "READY" if ok else "MISSING REQUIRED PREREQUISITES")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
