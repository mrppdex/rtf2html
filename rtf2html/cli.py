"""Command line interface: python -m rtf2html input.rtf -o output.html"""
from __future__ import annotations

import argparse
import pathlib
import sys

from . import convert


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        prog="rtf2html",
        description="Convert RTF or DOCX to standalone HTML using Word-compatible layout.",
    )
    ap.add_argument("input", type=pathlib.Path)
    ap.add_argument("-o", "--output", type=pathlib.Path)
    ap.add_argument("--show-hidden", action="store_true", help="show hidden (\\v) text")
    ap.add_argument("--continuous", action="store_true",
                    help="do not draw page sheets (continuous document)")
    ap.add_argument("--no-embed-fonts", action="store_true",
                    help="do not embed Word document fonts as data URIs")
    ap.add_argument("--stdout", action="store_true")
    args = ap.parse_args(argv)

    if not args.input.exists():
        print(f"not found: {args.input}", file=sys.stderr)
        return 2
    html = convert(args.input, show_hidden=args.show_hidden,
                   page_mode="continuous" if args.continuous else "sheets",
                   embed_fonts=not args.no_embed_fonts)
    if args.stdout:
        sys.stdout.write(html)
    else:
        output = args.output or args.input.with_suffix(".html")
        output.parent.mkdir(parents=True, exist_ok=True)
        output.write_text(html, encoding="utf-8")
        print(f"{args.input} -> {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
