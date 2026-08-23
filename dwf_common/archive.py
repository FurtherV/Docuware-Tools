"""Safe, deliberately small DWF/ZIP and XML primitives."""

from __future__ import annotations

import os
import stat
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path, PurePosixPath
from typing import Iterable

from lxml import etree


class DwfError(Exception):
    """An expected DWF input or output error suitable for CLI display."""


@dataclass
class DwfArchive:
    entries: list[tuple[zipfile.ZipInfo, bytes]]
    comment: bytes = b""


def _safe_member_name(name: str) -> str:
    if not name or "\\" in name or name.startswith("/"):
        raise DwfError(f"Unsafe archive path: {name!r}.")
    path = PurePosixPath(name)
    parts = path.parts
    if not parts or any(part in {"", ".", ".."} for part in parts):
        raise DwfError(f"Unsafe archive path: {name!r}.")
    if ":" in parts[0]:
        raise DwfError(f"Unsafe archive path: {name!r}.")
    return path.as_posix()


def _validate_entry_names(entries: Iterable[tuple[zipfile.ZipInfo, bytes]]) -> None:
    names: dict[str, str] = {}
    files: set[str] = set()
    directories: set[str] = set()
    for info, _ in entries:
        normalized = _safe_member_name(info.filename.rstrip("/"))
        folded = normalized.casefold()
        if folded in names:
            raise DwfError(
                f"Duplicate or case-colliding archive paths: {names[folded]!r} and {info.filename!r}."
            )
        names[folded] = info.filename
        mode = (info.external_attr >> 16) & 0o170000
        if mode == stat.S_IFLNK:
            raise DwfError(f"Archive contains a symbolic link: {info.filename!r}.")
        target = directories if info.is_dir() else files
        target.add(folded)

    for file_name in files:
        parts = PurePosixPath(file_name).parts
        for index in range(1, len(parts)):
            if PurePosixPath(*parts[:index]).as_posix() in files:
                raise DwfError(f"Archive path has a file/directory collision: {file_name!r}.")
        if file_name in directories:
            raise DwfError(f"Archive path is both a file and directory: {file_name!r}.")


def read_dwf(path: Path | str) -> DwfArchive:
    source = Path(path)
    if not source.is_file():
        raise DwfError(f"Input DWF does not exist or is not a file: {source}")
    try:
        with zipfile.ZipFile(source, "r") as archive:
            infos = archive.infolist()
            entries = [(info, archive.read(info)) for info in infos]
            comment = archive.comment
            bad_entry = archive.testzip()
    except (OSError, zipfile.BadZipFile, RuntimeError) as exc:
        raise DwfError(f"Input is not a readable DWF/ZIP archive: {exc}.") from exc
    if bad_entry is not None:
        raise DwfError(f"DWF failed CRC validation at {bad_entry!r}.")
    _validate_entry_names(entries)
    return DwfArchive(entries, comment)


def parse_xml(data: bytes, name: str) -> etree._ElementTree:
    parser = etree.XMLParser(
        resolve_entities=False,
        no_network=True,
        recover=False,
        remove_blank_text=False,
        load_dtd=False,
    )
    try:
        return etree.fromstring(data, parser=parser).getroottree()
    except etree.XMLSyntaxError as exc:
        raise DwfError(f"Invalid XML in {name!r}: {exc}.") from exc


def validate_xml_entries(
    entries: Iterable[tuple[zipfile.ZipInfo, bytes]], *, require_xml: bool = True
) -> None:
    xml_entries = [
        (info, data)
        for info, data in entries
        if not info.is_dir() and info.filename.lower().endswith(".xml")
    ]
    if require_xml and not xml_entries:
        raise DwfError("The DWF must contain at least one XML file.")
    for info, data in xml_entries:
        tree = parse_xml(data, info.filename)
        zone_ids: list[int] = []
        for zone in tree.xpath("//*[local-name()='Zone']"):
            values = zone.xpath("./*[local-name()='ZoneID']")
            if len(values) != 1:
                raise DwfError(
                    f"Every Zone in {info.filename!r} must contain exactly one ZoneID."
                )
            value = (values[0].text or "").strip()
            try:
                zone_ids.append(int(value))
            except ValueError as exc:
                raise DwfError(
                    f"ZoneID in {info.filename!r} must be an integer; found {value!r}."
                ) from exc
        if len(zone_ids) != len(set(zone_ids)):
            duplicates = sorted({value for value in zone_ids if zone_ids.count(value) > 1})
            raise DwfError(
                f"Duplicate ZoneID values in {info.filename!r}: "
                + ", ".join(map(str, duplicates))
                + "."
            )


def _temporary_file(destination: Path) -> Path:
    with tempfile.NamedTemporaryFile(
        prefix=f".{destination.name}.", suffix=".tmp", dir=destination.parent, delete=False
    ) as temporary:
        return Path(temporary.name)


def write_dwf(
    archive: DwfArchive,
    destination: Path | str,
    *,
    validate_xml: bool = True,
) -> Path:
    output = Path(destination)
    if output.exists():
        raise DwfError(f"Output file already exists: {output}")
    if not output.parent.is_dir():
        raise DwfError(f"Output directory does not exist: {output.parent}")
    _validate_entry_names(archive.entries)
    if validate_xml:
        validate_xml_entries(archive.entries)

    temporary: Path | None = None
    try:
        temporary = _temporary_file(output)
        with zipfile.ZipFile(temporary, "w") as target:
            target.comment = archive.comment
            for info, data in archive.entries:
                target.writestr(info, data)
        with zipfile.ZipFile(temporary, "r") as check:
            bad_entry = check.testzip()
            if bad_entry is not None:
                raise DwfError(f"Generated DWF failed ZIP validation at {bad_entry!r}.")
            validation_entries = [(info, check.read(info)) for info in check.infolist()]
        _validate_entry_names(validation_entries)
        if validate_xml:
            validate_xml_entries(validation_entries)
        if output.exists():
            raise DwfError(f"Output file was created by another process: {output}")
        os.replace(temporary, output)
        temporary = None
        return output
    except DwfError:
        raise
    except OSError as exc:
        raise DwfError(f"Could not write DWF: {exc}.") from exc
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def archive_from_directory(path: Path | str) -> DwfArchive:
    source = Path(path)
    if not source.is_dir():
        raise DwfError(f"Input directory does not exist or is not a directory: {source}")
    files: list[Path] = []
    for candidate in source.rglob("*"):
        if candidate.is_symlink():
            raise DwfError(f"Input directory contains a symbolic link: {candidate}")
        if candidate.is_file():
            files.append(candidate)
    if not files:
        raise DwfError(f"Input directory contains no files: {source}")

    relative_names: dict[str, str] = {}
    entries: list[tuple[zipfile.ZipInfo, bytes]] = []
    for candidate in sorted(files, key=lambda item: item.relative_to(source).as_posix().casefold()):
        relative = candidate.relative_to(source).as_posix()
        _safe_member_name(relative)
        folded = relative.casefold()
        if folded in relative_names:
            raise DwfError(
                f"Duplicate or case-colliding input paths: {relative_names[folded]!r} and {relative!r}."
            )
        relative_names[folded] = relative
        try:
            data = candidate.read_bytes()
        except OSError as exc:
            raise DwfError(f"Could not read {candidate}: {exc}.") from exc
        info = zipfile.ZipInfo(relative)
        info.compress_type = zipfile.ZIP_DEFLATED
        entries.append((info, data))

    version = next(
        (data for info, data in entries if info.filename.casefold() == "version.txt"), None
    )
    if version is None or not version.strip():
        raise DwfError("Input directory must contain a non-empty Version.txt.")
    validate_xml_entries(entries)
    return DwfArchive(entries)
