"""Pack and structurally validate a DocuWare DWF archive."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Sequence

from dwf_common import DwfError, archive_from_directory, write_dwf


def pack_dwf(input_path: Path | str, output_path: Path | str) -> Path:
    archive = archive_from_directory(input_path)
    return write_dwf(archive, output_path, validate_xml=True)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Pack and validate a DocuWare DWF archive.")
    parser.add_argument("input", type=Path, help="directory containing unpacked DWF files")
    parser.add_argument("--output", type=Path, required=True, help="new output .dwf file")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        output = pack_dwf(args.input, args.output)
    except DwfError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    print(f"Packed and validated {output}")
    return 0
