# DWF Packer

Build a DocuWare DWF from an unpacked directory:

```powershell
python -m dwf_packer unpacked --output rebuilt.dwf
```

The input must contain a non-empty `Version.txt` and at least one XML file. The
packer rejects unsafe paths, symbolic links, case collisions, malformed XML,
missing or non-integer zone IDs, and duplicate `ZoneID` values within one XML
document.

Validation is intentionally structural. The tool does not enforce form-field
mappings, geometry, GUIDs, web-control IDs, or arbitrary elements ending in
`ID`.

The output is created through a temporary file, reopened, CRC checked, and XML
validated again before it is moved into place. Existing output files are never
overwritten.
