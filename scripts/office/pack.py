#!/usr/bin/env python3
"""
pack.py — Rebuild a .docx from a directory produced by unpack.py.

Part of the word-agent XML fallback chain. The output is written to a temp
file, verified as a readable OOXML package, then atomically moved into place.

Usage:
    python3 pack.py <src_dir> <output.docx> [--original <original.docx>]

--original names the .docx the directory was unpacked from; any package part
present in it but missing from <src_dir> is copied through unchanged. This is
a safety net against parts lost during unpack (e.g. skipped unsafe entries)
or accidental deletion while editing.
"""

import argparse
import os
import sys
import tempfile
import zipfile


def pack(src_dir, output_path, original=None):
    if not os.path.isdir(src_dir):
        print(f"ERROR: not a directory: {src_dir}", file=sys.stderr)
        sys.exit(1)
    if not os.path.exists(os.path.join(src_dir, "[Content_Types].xml")):
        print("ERROR: [Content_Types].xml missing — not an unpacked docx dir.",
              file=sys.stderr)
        sys.exit(1)
    if original is not None and not zipfile.is_zipfile(original):
        print(f"ERROR: --original is not a valid .docx (zip) file: {original}",
              file=sys.stderr)
        sys.exit(1)

    out_dir = os.path.dirname(os.path.abspath(output_path)) or "."
    fd, tmp = tempfile.mkstemp(suffix=".docx", dir=out_dir)
    os.close(fd)
    count = 0
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            # [Content_Types].xml first is conventional for OOXML packages
            entries = []
            for base, _dirs, files in os.walk(src_dir):
                for name in files:
                    full = os.path.join(base, name)
                    rel = os.path.relpath(full, src_dir).replace(os.sep, "/")
                    entries.append((rel, full))
            entries.sort(key=lambda e: (e[0] != "[Content_Types].xml", e[0]))
            for rel, full in entries:
                zout.write(full, rel)
                count += 1
            restored = 0
            if original is not None:
                present = {rel for rel, _ in entries}
                with zipfile.ZipFile(original, "r") as zorig:
                    for entry in zorig.namelist():
                        if entry.endswith("/") or entry in present:
                            continue
                        zout.writestr(entry, zorig.read(entry))
                        restored += 1
                        count += 1
        with zipfile.ZipFile(tmp, "r") as zf:
            if "word/document.xml" not in zf.namelist():
                raise ValueError("word/document.xml missing from package")
        os.replace(tmp, output_path)
    except Exception:
        if os.path.exists(tmp):
            os.unlink(tmp)
        raise
    suffix = f" ({restored} restored from original)" if restored else ""
    print(f"Packed {count} entries → {output_path}{suffix}")


def main():
    ap = argparse.ArgumentParser(description="Rebuild a .docx from an unpacked directory")
    ap.add_argument("src", help="Directory produced by unpack.py")
    ap.add_argument("output", help="Output .docx path")
    ap.add_argument("--original",
                    help="Original .docx the directory was unpacked from; "
                         "parts missing from src are copied through from it")
    args = ap.parse_args()
    pack(args.src, args.output, original=args.original)


if __name__ == "__main__":
    main()
