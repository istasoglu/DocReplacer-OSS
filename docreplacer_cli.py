"""Command-line DocReplacer: works on Windows, macOS and Linux (PDF merging needs Windows + Office).

Examples:
  python docreplacer_cli.py "Templates/Acme" --find "Acme" --replace "Globex"
  python docreplacer_cli.py "Templates/Acme" --find "Acme" --replace "Globex" "Initech" --header-image logo.png
  python docreplacer_cli.py "Templates/Acme" --find "Acme" --replace-file names.txt --pdf
"""
import argparse
import sys
from pathlib import Path

import docreplacer_core as core


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="Copy a folder of Word documents and replace a phrase (and header images) in every copy.")
    parser.add_argument("source", help="Folder with the .docx files. It is copied, never edited.")
    parser.add_argument("--find", required=True, help="Text to find (case-insensitive).")
    parser.add_argument("--replace", nargs="*", default=[], help="One or more replacements; each makes its own copy.")
    parser.add_argument("--replace-file", help="Text file with one replacement per line.")
    parser.add_argument("--header-image", help="Image that replaces every picture in the page headers.")
    parser.add_argument("--no-zip", action="store_true", help="Don't create a ZIP of each finished copy.")
    parser.add_argument("--pdf", action="store_true", help="Also merge each copy into one PDF (Windows + Office).")
    args = parser.parse_args(argv)

    replacements = list(args.replace)
    if args.replace_file:
        lines = Path(args.replace_file).read_text(encoding="utf-8").splitlines()
        replacements += [line.strip() for line in lines if line.strip()]
    if not replacements:
        parser.error("give at least one --replace value or a --replace-file")

    def log(text, tag="info"):
        print(text)

    failures = 0
    for new in replacements:
        print(f"\n=== {args.find} -> {new}")
        try:
            result = core.prepare_copy(args.source, args.find, new, args.header_image, log=log,
                                       make_zip=not args.no_zip)
        except Exception as exc:
            print(f"Error: {exc}", file=sys.stderr)
            failures += 1
            continue
        if not result["ok"]:
            failures += 1
            continue
        if args.pdf:
            from pdf_combine import combine_to_pdf
            pdf = combine_to_pdf(result["folder"], log=log)
            print(f"PDF: {pdf['output']} ({pdf['pages']} pages)")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
