"""
Command line tool to validate PowerPoint (PPTX/POTX) OOXML files against XSD schemas and PowerPoint rules.

Usage:
    python validate.py <path> [--original <original_file>] [--auto-repair] [-v]

The first argument can be either:
- An unpacked directory containing the PowerPoint OOXML files
- A packed PowerPoint file (.pptx or .potx) which will be unpacked to a temp directory
"""

import argparse
import shlex
import sys
import tempfile
import zipfile
from pathlib import Path

from helpers import OOXML_FAMILY, folder_entries, rezip, safe_extract
from validators import PPTXSchemaValidator


def _as_argument(path: Path) -> str:
    name = str(path)
    return shlex.quote("./" + name if name.startswith("-") else name)


def _count(folders: list[str]) -> str:
    return "1 folder entry" if len(folders) == 1 else f"{len(folders)} folder entries"


def _fail(message: str):
    print(f"Error: {message}", file=sys.stderr)
    sys.exit(2)


def _unpack(package: Path, dest: Path):
    try:
        with zipfile.ZipFile(package, "r") as zf:
            safe_extract(zf, dest)
    except Exception as e:  
        _fail(f"cannot unpack {package}: {e}")


def main():
    parser = argparse.ArgumentParser(description="Validate PowerPoint (PPTX/POTX) OOXML files")
    parser.add_argument(
        "path",
        help="Path to unpacked directory or packed PowerPoint file (.pptx or .potx)",
    )
    parser.add_argument(
        "--original",
        required=False,
        default=None,
        help="Path to original file (.pptx or .potx). If omitted, all XSD errors are reported.",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="Enable verbose output",
    )
    parser.add_argument(
        "--auto-repair",
        action="store_true",
        help="Automatically repair common issues. "
        "Modifies the input in place: repairs to a packed file are written back to it.",
    )
    args = parser.parse_args()

    path = Path(args.path)
    if not path.exists():
        _fail(f"{path} does not exist")

    original_file = None
    if args.original:
        original_file = Path(args.original)
        if not original_file.is_file():
            _fail(f"{original_file} is not a file")
        if original_file.suffix.lower() not in OOXML_FAMILY:
            _fail(f"{original_file} must be one of: {', '.join(sorted(OOXML_FAMILY))}")
        with tempfile.TemporaryDirectory() as scratch:
            _unpack(original_file, Path(scratch))

    family = OOXML_FAMILY.get((original_file or path).suffix.lower())
    if family is None:
        _fail(
            f"Cannot determine file type from {path}. Use --original or provide one of: {', '.join(sorted(OOXML_FAMILY))}."
        )

    packed_file = None
    temp_dir_ctx = None
    if path.is_file() and path.suffix.lower() in OOXML_FAMILY:
        packed_file = path
        temp_dir_ctx = tempfile.TemporaryDirectory()
        unpacked_dir = Path(temp_dir_ctx.name)
        _unpack(path, unpacked_dir)
    else:
        if not path.is_dir():
            _fail(f"{path} is not a directory or PowerPoint file")
        unpacked_dir = path

    if family != "pptx":
        print(f"Error: Validation in commercial-pptx-studio supports PPTX/POTX only (got {family})")
        sys.exit(1)

    validators = [
        PPTXSchemaValidator(unpacked_dir, original_file, verbose=args.verbose),
    ]

    folders = folder_entries(packed_file) if packed_file is not None else []

    unsaved_repairs = 0
    if args.auto_repair:
        total_repairs = sum(v.repair() for v in validators)
        if total_repairs:
            print(f"Auto-repaired {total_repairs} issue(s)")
        if packed_file is not None and (total_repairs or folders):
            try:
                rezip(unpacked_dir, packed_file)
            except OSError as e:
                unsaved_repairs = total_repairs
                left = []
                if total_repairs:
                    left.append(f"{total_repairs} repair(s) not saved")
                if folders:
                    left.append(f"{_count(folders)} in its ZIP")
                print(f"Could not write {packed_file} ({e.strerror or e}): it is as it was, "
                      f"with {' and '.join(left)}. Run --auto-repair on a copy in a folder "
                      "you can write to.")
            else:
                if folders:
                    print(f"Removed {_count(folders)} from the ZIP")
                print(f"Wrote repaired file to {packed_file}")
    elif folders:
        print(
            f"Note: {_count(folders)} in the ZIP. Such files have failed to open or co-edit "
            f"through a cloud service. Remove them: zip -dq {_as_argument(packed_file)} '*/'"
        )

    success = all([v.validate() for v in validators])

    if unsaved_repairs:
        print(f"FAILED - {packed_file} was not rewritten and still has the {unsaved_repairs} "
              "issue(s) repaired above; the checks ran on a repaired copy")
        success = False

    if temp_dir_ctx is not None:
        temp_dir_ctx.cleanup()

    if success:
        print("All validations PASSED!")

    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
