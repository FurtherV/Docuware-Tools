# Excel Form Grid Builder

This tool replaces manual `ROWFRAME2`, `ROWFRAME3`, and similar PDF zones with
geometry calculated from an XLSX range and four DocuWare table-bound markers.

## DocuWare template

Marker names are alphanumeric and must be entered exactly as shown.

### Web form

1. Add a `SpacerField` whose ID is `ROWSTART`.
2. Put one template row of controls below it.
3. Include `ROWID` in every template control ID, such as `NameROWID`.
4. Add a `SpacerField` whose ID is `ROWSTOP` below the template row.

The controls are cloned for every Excel row. `ROWID` becomes `1`, `2`, and so
on. Controls below `ROWSTOP` are moved down.

### PDF form

Create and format one row of PDF zones. Each zone mapping must contain `ROWID`
and match a template web-control ID. Their left-to-right order must match the
Excel columns.

Add four reference zones whose `SampleText` values are:

- `TABLELEFT` — its `X` is the table's left edge.
- `TABLETOP` — its `Y` is the table's top edge.
- `TABLERIGHT` — its `X + W` is the table's right edge.
- `TABLEBOTTOM` — its `Y + H` is the table's bottom edge.

All reference and template zones must be on the same page and use the same
positive `OriginalImageWidth`. The template zones must fit in the calculated
first row. The four reference zones are removed from the generated DWF.

## Excel range

Supply a single rectangular range containing only data rows—do not include
headers. All rows must have equal height, no cells may be merged, and rows or
columns may not be hidden. Empty cells and formulas are allowed.

Excel column widths determine the relative PDF column widths. The number of
rows determines how many web-control rows and PDF-zone rows are generated.

## Usage

```powershell
python -m form_grid_builder template.dwf `
    --excel source.xlsx `
    --excel-range "Tabelle1!A7:AB36" `
    --output result.dwf
```

If `--output` is omitted, the default is `template_grid.dwf`. A successful run
always creates the DWF plus `result_preview.png` and `result_preview.html`.
The PNG is rendered from the PDF embedded in the DWF at the exact DocuWare
coordinate width.

To preview existing zones without generating rows:

```powershell
python -m form_grid_builder template.dwf --preview-only
```

Use `--preview-output zones.html` to choose the HTML name; the PNG uses the same
base name with a `.png` extension.

The command rejects invalid markers, XML, mappings, Excel geometry, duplicate
IDs, output collisions, zero-sized cells, and PDF/DocuWare coordinate mismatch.
