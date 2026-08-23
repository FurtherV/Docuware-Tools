# DocuWare Tools

Small Python utilities for inspecting and modifying DocuWare DWF form archives.
They are source tools intended to be run from this repository; there is no
installer, GUI, or executable build.

## Tools

- [Excel form grid builder](form_grid_builder/README.md) — expands one
  DocuWare template row using the row count and column widths of an XLSX range.
- [DWF unpacker](dwf_unpacker/README.md) — safely extracts a DWF for inspection
  or editing.
- [DWF packer](dwf_packer/README.md) — rebuilds a DWF and validates its ZIP,
  XML, and `ZoneID` structure.

The tools share the archive and XML helpers in `dwf_common`, so their files are
interoperable. A normal workflow is:

```powershell
python -m pip install -r requirements.txt

python -m dwf_unpacker template.dwf --output template_files
# Edit files in template_files if necessary.
python -m dwf_packer template_files --output configured.dwf
python -m form_grid_builder configured.dwf `
    --excel source.xlsx `
    --excel-range "Tabelle1!A7:AB36" `
    --output result.dwf
python -m dwf_unpacker result.dwf --output result_files
```

Run every command from the repository root. Existing output files and
directories are never overwritten.

## Tests

```powershell
python -m unittest discover -s tests -v
```

The files `form_grid_builder.py`, `form_grid_builder_v2.py`, and
`form_grid_builder_v3.py` are older standalone versions retained for reference.
The modular implementation is the `form_grid_builder` folder and should be run
with `python -m form_grid_builder`.
