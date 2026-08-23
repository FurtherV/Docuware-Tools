import tempfile
import unittest
import zipfile
from pathlib import Path

import fitz
from lxml import etree
from openpyxl import Workbook

from dwf_common import DwfError
from dwf_packer import pack_dwf
from dwf_unpacker import unpack_dwf
from form_grid_builder import FormGridError, convert_dwf, create_zone_preview


NS = "http://dev.docuware.com/settings/forms"
XSI = "http://www.w3.org/2001/XMLSchema-instance"


def qname(name):
    return f"{{{NS}}}{name}"


def child(parent, name, value=""):
    element = etree.SubElement(parent, qname(name))
    element.text = str(value)
    return element


def add_control(parent, field_id, field_type, y, height, label=None):
    control = etree.SubElement(parent, qname("WebFormControl"))
    control.set(f"{{{XSI}}}type", field_type)
    child(control, "ID", field_id)
    child(control, "Label", label if label is not None else field_id)
    child(control, "Type", field_type)
    position = child(control, "Position")
    for name, value in (("x", 0), ("y", y), ("width", 12), ("height", height)):
        child(position, name, value)
    child(control, "Hidden", "false")
    child(control, "Readonly", "false")
    child(control, "Required", "false")
    if field_type == "SpacerField":
        child(control, "DisplayLine", "true")
    return control


def add_zone(parent, zone_id, mapping, sample, x, y, width, height, field_type="TextField"):
    zone = etree.SubElement(parent, qname("Zone"))
    values = {
        "ZoneID": zone_id,
        "Type": "dynamictext",
        "PageNumber": 0,
        "X": x,
        "Y": y,
        "W": width,
        "H": height,
        "MappedWebFormFieldName": mapping,
        "MappedWebFormFieldType": field_type if mapping else "",
        "FillAreaName": mapping or f"Area{zone_id}",
        "SampleText": sample,
        "FontType": "Arial",
        "FontSize": 10,
        "FontColor": "#000000",
        "FontWeightBold": "false",
        "FontWeightItalic": "false",
        "FontWeightUnderlined": "false",
        "TextAlignment": "Left",
        "OriginalImageWidth": 100,
        "WrapText": "true",
    }
    for name, value in values.items():
        child(zone, name, value)
    return zone


def form_xml(duplicate_mapping=False):
    root = etree.Element(qname("FormConfig"), nsmap={None: NS, "xsi": XSI})
    fields = child(child(root, "WebForm"), "Fields")
    add_control(fields, "Existing", "TextField", 0, 2)
    add_control(fields, "ROWSTART", "SpacerField", 10, 1)
    add_control(fields, "fieldAROWID", "TextField", 11, 2, "Field A ROWID")
    add_control(fields, "fieldBROWID", "NumberField", 13, 2)
    add_control(fields, "ROWSTOP", "SpacerField", 16, 1)
    add_control(fields, "Footer", "TextField", 18, 2)

    template = child(child(root, "FormTemplates"), "FormTemplateConfig")
    child(template, "Guid", "template-guid")
    child(template, "FileName", "document.pdf")
    zones = child(template, "Zones")
    add_zone(zones, 1, "Existing", "Example", 1, 1, 8, 3)
    add_zone(zones, 2, "", "TABLELEFT", 0, 5, 1, 1)
    add_zone(zones, 3, "", "TABLETOP", 5, 10, 1, 1)
    add_zone(zones, 4, "", "TABLERIGHT", 99, 5, 1, 1)
    add_zone(zones, 5, "", "TABLEBOTTOM", 5, 29, 1, 1)
    add_zone(zones, 6, "fieldAROWID", "Example", 1, 10, 30, 10)
    add_zone(
        zones,
        7,
        "fieldAROWID" if duplicate_mapping else "fieldBROWID",
        "Example",
        36,
        10,
        60,
        10,
        "NumberField",
    )
    return etree.tostring(root, encoding="UTF-8", xml_declaration=True)


def pdf_bytes():
    document = fitz.open()
    document.new_page(width=100, height=50)
    data = document.tobytes()
    document.close()
    return data


def write_dwf(path, xml_data=None):
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("form.xml", xml_data if xml_data is not None else form_xml())
        archive.writestr("Version.txt", b"FormConfig\r\n19.0.0.0")
        archive.writestr("template/document.pdf", pdf_bytes())
        archive.writestr("assets/unchanged.bin", b"keep-me")


def write_excel(path, *, merged=False, unequal_rows=False, columns=2):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Grid"
    sheet.column_dimensions["A"].width = 10
    sheet.column_dimensions["B"].width = 20
    if columns == 3:
        sheet.column_dimensions["C"].width = 10
    sheet.row_dimensions[2].height = 20
    sheet.row_dimensions[3].height = 21 if unequal_rows else 20
    if merged:
        sheet.merge_cells("A2:B2")
    workbook.save(path)


def xml_value(element, name):
    return element.xpath(f"string(./*[local-name()='{name}'])")


class ToolTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.directory = Path(self.temporary_directory.name)
        self.source = self.directory / "input.dwf"
        self.excel = self.directory / "source.xlsx"
        self.output = self.directory / "output.dwf"

    def tearDown(self):
        self.temporary_directory.cleanup()

    def parse_output(self):
        with zipfile.ZipFile(self.output) as archive:
            return etree.fromstring(archive.read("form.xml"))

    def test_grid_uses_excel_boundaries_and_creates_preview(self):
        write_dwf(self.source)
        write_excel(self.excel)
        result = convert_dwf(self.source, self.output, self.excel, "Grid!A2:B3")

        self.assertEqual(result.controls_created, 4)
        self.assertEqual(result.zones_created, 4)
        self.assertTrue(result.png_path.is_file())
        self.assertTrue(result.preview_path.is_file())
        with zipfile.ZipFile(self.output) as archive:
            self.assertEqual(archive.read("assets/unchanged.bin"), b"keep-me")

        root = self.parse_output()
        zones = {
            xml_value(zone, "MappedWebFormFieldName"): zone
            for zone in root.xpath("//*[local-name()='Zone']")
            if xml_value(zone, "MappedWebFormFieldName").startswith("field")
        }
        self.assertEqual(set(zones), {"fieldA1", "fieldB1", "fieldA2", "fieldB2"})
        self.assertEqual(
            tuple(int(xml_value(zones["fieldA1"], name)) for name in ("X", "Y", "W", "H")),
            (0, 10, 34, 10),
        )
        self.assertEqual(
            tuple(int(xml_value(zones["fieldB2"], name)) for name in ("X", "Y", "W", "H")),
            (34, 20, 66, 10),
        )
        samples = [xml_value(zone, "SampleText") for zone in root.xpath("//*[local-name()='Zone']")]
        self.assertFalse(set(samples) & {"TABLELEFT", "TABLETOP", "TABLERIGHT", "TABLEBOTTOM"})
        ids = [int(xml_value(zone, "ZoneID")) for zone in root.xpath("//*[local-name()='Zone']")]
        self.assertEqual(len(ids), len(set(ids)))
        self.assertNotIn("ROWID", etree.tostring(root, encoding="unicode"))

    def test_excel_merged_cells_unequal_rows_and_column_mismatch_are_rejected(self):
        write_dwf(self.source)
        write_excel(self.excel, merged=True)
        with self.assertRaisesRegex(FormGridError, "Merged cells"):
            convert_dwf(self.source, self.output, self.excel, "Grid!A2:B3")

        self.excel.unlink()
        write_excel(self.excel, unequal_rows=True)
        with self.assertRaisesRegex(FormGridError, "equal height"):
            convert_dwf(self.source, self.output, self.excel, "Grid!A2:B3")

        self.excel.unlink()
        write_excel(self.excel, columns=3)
        with self.assertRaisesRegex(FormGridError, "3 columns"):
            convert_dwf(self.source, self.output, self.excel, "Grid!A2:C3")

    def test_duplicate_mapping_is_rejected(self):
        write_dwf(self.source, form_xml(duplicate_mapping=True))
        write_excel(self.excel)
        with self.assertRaisesRegex(FormGridError, "mappings must be unique"):
            convert_dwf(self.source, self.output, self.excel, "Grid!A2:B3")

    def test_legacy_pdf_markers_are_rejected(self):
        write_dwf(self.source, form_xml().replace(b"TABLELEFT", b"ROWFRAME2"))
        write_excel(self.excel)
        with self.assertRaisesRegex(FormGridError, "Legacy PDF row markers"):
            convert_dwf(self.source, self.output, self.excel, "Grid!A2:B3")

    def test_preview_only_renders_embedded_pdf(self):
        write_dwf(self.source)
        png = self.directory / "zones.png"
        html = self.directory / "zones.html"
        result = create_zone_preview(self.source, png, html)
        self.assertEqual((result.page, result.width, result.zones), (1, 100, 7))
        self.assertTrue(png.is_file())
        self.assertIn("data:image/png;base64", html.read_text(encoding="utf-8"))

    def test_unpack_pack_round_trip_and_grid_interoperation(self):
        write_dwf(self.source)
        unpacked = self.directory / "unpacked"
        unpack_dwf(self.source, unpacked)
        rebuilt = self.directory / "rebuilt.dwf"
        pack_dwf(unpacked, rebuilt)
        with zipfile.ZipFile(self.source) as original, zipfile.ZipFile(rebuilt) as packed:
            self.assertEqual(
                {name: original.read(name) for name in original.namelist()},
                {name: packed.read(name) for name in packed.namelist()},
            )
        write_excel(self.excel)
        convert_dwf(rebuilt, self.output, self.excel, "Grid!A2:B3")
        generated = self.directory / "generated"
        unpack_dwf(self.output, generated)
        pack_dwf(generated, self.directory / "generated-repacked.dwf")

    def test_packer_rejects_broken_xml_and_duplicate_zone_ids(self):
        folder = self.directory / "files"
        folder.mkdir()
        (folder / "Version.txt").write_text("FormConfig\n19", encoding="utf-8")
        (folder / "form.xml").write_text("<broken>", encoding="utf-8")
        with self.assertRaisesRegex(DwfError, "Invalid XML"):
            pack_dwf(folder, self.output)

        (folder / "form.xml").write_bytes(form_xml().replace(b"<ZoneID>7", b"<ZoneID>6"))
        with self.assertRaisesRegex(DwfError, "Duplicate ZoneID"):
            pack_dwf(folder, self.output)

    def test_unpacker_rejects_unsafe_path(self):
        with zipfile.ZipFile(self.source, "w") as archive:
            archive.writestr("../escape.txt", b"bad")
        with self.assertRaisesRegex(DwfError, "Unsafe archive path"):
            unpack_dwf(self.source, self.directory / "out")


if __name__ == "__main__":
    unittest.main()
