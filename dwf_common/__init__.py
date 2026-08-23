"""Small shared helpers for the DocuWare command-line tools."""

from .archive import (
    DwfArchive,
    DwfError,
    archive_from_directory,
    parse_xml,
    read_dwf,
    validate_xml_entries,
    write_dwf,
)

__all__ = [
    "DwfArchive",
    "DwfError",
    "archive_from_directory",
    "parse_xml",
    "read_dwf",
    "validate_xml_entries",
    "write_dwf",
]
