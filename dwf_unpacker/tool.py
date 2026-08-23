"""Safely unpack a DocuWare DWF archive."""

from __future__ import annotations

import argparse
import os
import shutil
import sys
import tempfile
from pathlib import Path, PurePosixPath
from typing import Sequence

from dwf_common import DwfError, read_dwf


def unpack_dwf(input_path: Path | str, output_path: Path | str) -> Path:
    source, destination = Path(input_path), Path(output_path)
    if destination.exists():
        raise DwfError(f"Output directory already exists: {destination}")
    if not destination.parent.is_dir():
        raise DwfError(f"Output parent directory does not exist: {destination.parent}")
    archive = read_dwf(source)

    temporary = Path(
        tempfile.mkdtemp(prefix=f".{destination.name}.", dir=destination.parent)
    )
    finalized = False
    try:
        for info, data in archive.entries:
            relative = Path(*PurePosixPath(info.filename.rstrip("/")).parts)
            target = temporary / relative
            if info.is_dir():
                target.mkdir(parents=True, exist_ok=True)
            else:
                target.parent.mkdir(parents=True, exist_ok=True)
                target.write_bytes(data)
        if destination.exists():
            raise DwfError(f"Output directory was created by another process: {destination}")
        os.replace(temporary, destination)
        finalized = True
        return destination
    except DwfError:
        raise
    except OSError as exc:
        raise DwfError(f"Could not unpack DWF: {exc}.") from exc
    finally:
        if not finalized:
            shutil.rmtree(temporary, ignore_errors=True)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Safely unpack a DocuWare DWF archive.")
    parser.add_argument("input", type=Path, help="input .dwf file")
    parser.add_argument("--output", type=Path, required=True, help="new output directory")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        output = unpack_dwf(args.input, args.output)
    except DwfError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    print(f"Unpacked {args.input} to {output}")
    return 0
