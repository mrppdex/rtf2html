#!/usr/bin/env python3
"""Convert RTF (or other documents) to HTML/PDF using the installed Microsoft Word.

This is the ground-truth harness for rtf2html: Word itself opens each RTF and
saves it via its own converter.  Requires macOS + Microsoft Word and the
automation permission for the process running this script.

Usage:
  python3 tools/word_export.py probe/rtf probe/out --formats html,pdf
"""
from __future__ import annotations

import argparse
import pathlib
import subprocess
import sys

FMT_ENUM = {
    "html": "format HTML",
    "filtered": "format filtered HTML",
    "pdf": "format PDF",
    "rtf": "format RTF",
    "docx": "format document",
}


def applescript_quote(s: str) -> str:
    return '"' + s.replace("\\", "\\\\").replace('"', '\\"') + '"'


def convert(src: pathlib.Path, dst: pathlib.Path, fmt: str) -> subprocess.CompletedProcess:
    script = f"""tell application "Microsoft Word"
  activate
  set display alerts to alerts none
  try
    open {applescript_quote(str(src))}
    set d to active document
    save as d file name {applescript_quote(str(dst))} file format {FMT_ENUM[fmt]}
    close d saving no
    return "OK"
  on error errMsg number errNum
    try
      close active document saving no
    end try
    return "ERR " & errNum & ": " & errMsg
  end try
end tell
"""
    return subprocess.run(["osascript", "-"], input=script, text=True, capture_output=True)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("input", type=pathlib.Path)
    ap.add_argument("output", type=pathlib.Path)
    ap.add_argument("--formats", default="html")
    ap.add_argument("--pattern", default="*.rtf")
    ap.add_argument("--timeout", type=float, default=90.0, help="per-file timeout seconds")
    ap.add_argument("--keep-going", action="store_true", default=True)
    args = ap.parse_args()

    args.output.mkdir(parents=True, exist_ok=True)
    formats = [f.strip() for f in args.formats.split(",") if f.strip()]
    failures = 0
    for src in sorted(args.input.glob(args.pattern)):
        for fmt in formats:
            ext = "html" if fmt in ("html", "filtered") else ("docx" if fmt == "docx" else fmt)
            dst = args.output / (src.stem + "." + ext)
            try:
                proc = convert(src.resolve(), dst.resolve(), fmt)
            except subprocess.TimeoutExpired:
                print(f"TIMEOUT {src} ({fmt})", file=sys.stderr)
                failures += 1
                continue
            out = (proc.stdout or "").strip()
            if proc.returncode != 0 or not out.startswith("OK"):
                failures += 1
                print(f"FAIL {src} ({fmt}): {proc.stderr.strip() or out}", file=sys.stderr)
            else:
                print(f"{src} -> {dst}")
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
