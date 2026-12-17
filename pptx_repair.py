#!/usr/bin/env python3
"""Pre-delivery validator and repair CLI for .pptx decks.

Usage:
    python3 pptx_repair.py check deck.pptx [--no-libreoffice]
    python3 pptx_repair.py fix deck.pptx [-o output.pptx] [--no-libreoffice]
    python3 pptx_repair.py nomotion deck.pptx [-o output.pptx] [--all-transitions]

check    runs pptx_check.py
fix      backs up an in-place edit, repairs the package, repacks it, and re-checks
nomotion writes a static twin (Morph and Zoom become Fade; animations are removed)
"""
from __future__ import annotations

import argparse
import os
import shutil
import sys
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path

HERE = os.path.dirname(os.path.realpath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import pptx_check  # noqa: E402
import pptx_nomotion  # noqa: E402
import pptx_package_fix  # noqa: E402


def cmd_check(args) -> int:
    return pptx_check.main(args.deck, use_lo=not args.no_libreoffice)


def cmd_nomotion(args) -> int:
    argv = [args.deck]
    if args.output:
        argv.extend(["--out", args.output])
    if args.all_transitions:
        argv.append("--all-transitions")
    return pptx_nomotion.main(argv)


def cmd_fix(args) -> int:
    src = Path(args.deck).resolve()
    if not src.is_file():
        print(f"not a file: {src}")
        return 2
    if not zipfile.is_zipfile(src):
        print(f"not a pptx zip: {src}")
        return 2
    out = Path(args.output).resolve() if args.output else src
    if out == src:
        backup = _backup_path(src)
        shutil.copy2(src, backup)
        print(f"backup: {backup}")
    elif out.parent and not out.parent.is_dir():
        print(f"output directory does not exist: {out.parent}")
        return 2
    work = Path(tempfile.mkdtemp(prefix="pptx-repair-"))
    tmp_out = out.with_name(out.name + ".tmp")
    try:
        _unpack(src, work)
        for line in pptx_package_fix.fix_unpacked(work):
            print(line)
        _repack(src, work, tmp_out)
        os.replace(tmp_out, out)
    except Exception as exc:
        print(f"repair failed: {exc}")
        if tmp_out.exists():
            tmp_out.unlink()
        return 2
    finally:
        shutil.rmtree(work, ignore_errors=True)
    print(f"wrote: {out}")
    print("re-check:")
    return pptx_check.main(str(out), use_lo=not args.no_libreoffice)


def _backup_path(src: Path) -> Path:
    stamp = datetime.now().strftime("%Y%m%d")
    candidate = Path(str(src) + f".bak-{stamp}")
    if not candidate.exists():
        return candidate
    for letter in "bcdefghijklmnopqrstuvwxyz":
        candidate = Path(str(src) + f".bak-{stamp}{letter}")
        if not candidate.exists():
            return candidate
    raise RuntimeError(f"too many backups already exist for {src.name}")


def _member_path(dest: Path, name: str) -> Path:
    if name.startswith("/") or name.startswith("\\") or "\\" in name:
        raise ValueError(f"unsafe zip entry: {name}")
    parts = Path(name).parts
    if ".." in parts:
        raise ValueError(f"unsafe zip entry: {name}")
    target = (dest / name).resolve()
    root = dest.resolve()
    if os.path.commonpath([str(root), str(target)]) != str(root):
        raise ValueError(f"unsafe zip entry: {name}")
    return target


def _unpack(src: Path, dest: Path) -> None:
    dest.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(src) as zf:
        for info in zf.infolist():
            name = info.filename
            if not name or name.endswith("/"):
                continue
            target = _member_path(dest, name)
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(zf.read(name))


def _safe_date(date_time):
    year, month, day = date_time[:3]
    if year < 1980 or month == 0 or day == 0:
        return (1980, 1, 1, 0, 0, 0)
    return date_time


def _repack(original: Path, unpacked: Path, dest: Path) -> None:
    """Write a zip with [Content_Types].xml first, then the original entry order."""
    with zipfile.ZipFile(original) as zf:
        original_names = [
            info.filename
            for info in zf.infolist()
            if info.filename and not info.filename.endswith("/")
        ]
        dates = {info.filename: info.date_time for info in zf.infolist()}
    on_disk = []
    for path in unpacked.rglob("*"):
        if path.is_file():
            on_disk.append(path.relative_to(unpacked).as_posix())
    present = set(on_disk)
    ordered = []
    if "[Content_Types].xml" in present:
        ordered.append("[Content_Types].xml")
    for name in original_names:
        if name in present and name not in ordered:
            ordered.append(name)
    for name in sorted(on_disk):
        if name not in ordered:
            ordered.append(name)
    dest.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(dest, "w") as zout:
        for name in ordered:
            info = zipfile.ZipInfo(name, date_time=_safe_date(dates.get(name, (1980, 1, 1, 0, 0, 0))))
            info.compress_type = zipfile.ZIP_DEFLATED
            zout.writestr(info, (unpacked / name).read_bytes())


def build_parser():
    parser = argparse.ArgumentParser(
        description="Validate and repair PowerPoint decks before delivery."
    )
    sub = parser.add_subparsers(dest="command", required=True)

    check = sub.add_parser("check", help="Run the pre-delivery checker")
    check.add_argument("deck", help="Deck to check")
    check.add_argument(
        "--no-libreoffice",
        action="store_true",
        help="Skip the LibreOffice PDF render",
    )
    check.set_defaults(func=cmd_check)

    fix = sub.add_parser("fix", help="Repair a deck and re-run the checker")
    fix.add_argument("deck", help="Deck to repair")
    fix.add_argument(
        "-o",
        "--output",
        help="Write the repaired deck here (default: edit in place, after a backup)",
    )
    fix.add_argument(
        "--no-libreoffice",
        action="store_true",
        help="Skip the LibreOffice PDF render when re-checking",
    )
    fix.set_defaults(func=cmd_fix)

    nomotion = sub.add_parser("nomotion", help="Write a static twin of a deck")
    nomotion.add_argument("deck", help="Source deck")
    nomotion.add_argument("-o", "--output", help="Output path (default: <name>-static.pptx)")
    nomotion.add_argument(
        "--all-transitions",
        action="store_true",
        help="Also turn every non-fade transition into a Fade",
    )
    nomotion.set_defaults(func=cmd_nomotion)
    return parser


def main(argv=None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
