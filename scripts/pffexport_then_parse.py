#!/usr/bin/env python3
"""
Wrapper for libpff's pffexport command, then parse exported files with distill_outlook_mail.py.

Use this when direct pypff Python bindings are unavailable but the `pffexport` CLI exists.
"""
from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path


def main() -> None:
    parser = argparse.ArgumentParser(description="Run pffexport on PST/OST and parse exported mail files.")
    parser.add_argument("--input", type=Path, required=True, help=".pst or .ost file")
    parser.add_argument("--export-dir", type=Path, required=True, help="Directory for pffexport output")
    parser.add_argument("--jsonl", type=Path, required=True, help="Parsed JSONL output")
    parser.add_argument("--pffexport", default="pffexport", help="Path to pffexport executable")
    args = parser.parse_args()

    if shutil.which(args.pffexport) is None and not Path(args.pffexport).exists():
        print("pffexport not found. Install libpff tools or provide --pffexport path.", file=sys.stderr)
        raise SystemExit(2)

    args.export_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run([args.pffexport, "-t", str(args.export_dir), str(args.input)], check=True)

    script_dir = Path(__file__).resolve().parent
    parser_script = script_dir / "distill_outlook_mail.py"
    subprocess.run([sys.executable, str(parser_script), "parse", str(args.export_dir), str(args.jsonl)], check=True)


if __name__ == "__main__":
    main()
