import io
import sys
import tempfile
import unittest
from pathlib import Path
from threading import Event
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from engine import DataRow, InputError, NS, WordTemplate, app_values, export_batch, read_sheet, safe_filename, validate_row

BASE = Path(__file__).resolve().parents[1]


class EngineTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.template = WordTemplate(BASE / "templates/Lenh_dieu_phuong_tien_Mau06.docx")
        self.data = read_sheet(BASE / "templates/Book1.xlsx", "Sheet1")
        self.row = self.data.rows[0]
        # The shipped workbook leaves the approving officer and plate for the user to fill in.
        self.row.values["@phophong"] = self.row.values.get("@phophong") or "Thượng tá Lãnh Đạo Thử"
        self.row.values["@bienso"] = self.row.values.get("@bienso") or "50A-000.00"

    def tearDown(self):
        self.temp.cleanup()

    def write_book(self, changes=None):
        wb = Workbook()
        ws = wb.active
        ws.title = "Du lieu"
        ws.append(self.data.headers)
        ws.append([self.row.values[h] for h in self.data.headers])
        if changes:
            changes(ws)
        path = self.root / "input.xlsx"
        wb.save(path)
        wb.close()
        return path

    def custom_template(self):
        path = self.root / "split.docx"
        with ZipFile(path, "w", ZIP_DEFLATED) as z:
            z.writestr("word/document.xml", '''<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
                <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Trước @lai</w:t></w:r><w:r><w:t>xe — @litf / @lit!</w:t></w:r></w:p>
                <w:p><w:r><w:t>@laixe @laixe @lit @litf</w:t></w:r></w:p>
                <w:p><w:r><w:t>test@example.com</w:t></w:r></w:p>
                </w:body></w:document>''')
            z.writestr("word/header1.xml", '''<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>@lai</w:t></w:r><w:r><w:t>xe</w:t></w:r></w:p></w:hdr>''')
            z.writestr("word/footer1.xml", '''<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>@lit</w:t></w:r></w:p></w:ftr>''')
            z.writestr("word/media/photo.bin", b"untouched image data")
        return WordTemplate(path)

    def test_real_input_ignores_99_formatted_blank_rows(self):
        self.assertEqual(len(self.data.headers), 20)
        self.assertEqual([r.number for r in self.data.rows], [2])
        self.assertEqual(self.data.last_row, 2)
        self.assertEqual(validate_row(self.row, self.template), [])

    def test_real_template_preserves_untouched_parts_and_repeats(self):
        result = self.template.render(self.row.values)
        with ZipFile(io.BytesIO(self.template.content)) as before, ZipFile(io.BytesIO(result)) as after:
            self.assertEqual(before.namelist(), after.namelist())
            for name in before.namelist():
                if name not in self.template.parts and name != "word/styles.xml":
                    self.assertEqual(before.read(name), after.read(name), name)
            document = etree.fromstring(after.read("word/document.xml"))
            text = "".join(document.itertext())
            for token in self.template.tokens:
                self.assertNotIn(token, text)
            self.assertGreaterEqual(text.count(self.row.values["@loaixe"]), 2)
            self.assertGreaterEqual(text.count(self.row.values["@diemden"]), 2)
            original = etree.fromstring(before.read("word/document.xml"))
            self.assertEqual(len(original.findall(".//w:rPr", NS)), len(document.findall(".//w:rPr", NS)))
            self.assertEqual(etree.tostring(original.find(".//w:sectPr", NS)), etree.tostring(document.find(".//w:sectPr", NS)))

    def test_split_runs_aliases_prefixes_header_footer_unicode_and_xml(self):
        template = self.custom_template()
        value = "Đặng <Hải> & Bình"
        result = template.render({"@laixe": value, "@lit": "15"})
        with ZipFile(io.BytesIO(result)) as z:
            root = etree.fromstring(z.read("word/document.xml"))
            ps = root.findall(".//w:p", NS)
            texts = ["".join(p.itertext()) for p in ps]
            self.assertEqual(texts[0], f"Trước {value} — 15 / 15!")
            self.assertEqual(texts[1], f"{value} {value} 15 15")
            self.assertEqual(texts[2], "test@example.com")
            self.assertIsNotNone(root.find(".//w:rPr/w:b", NS))
            self.assertEqual("".join(etree.fromstring(z.read("word/header1.xml")).itertext()), value)
            self.assertEqual("".join(etree.fromstring(z.read("word/footer1.xml")).itertext()), "15")
            self.assertEqual(z.read("word/media/photo.bin"), b"untouched image data")

    def test_approver_fills_every_position_and_truban_is_an_alias(self):
        self.assertIn("@phophong", self.template.required)
        self.assertIn("@trucban", self.template.required)
        self.assertNotIn("@truban", self.template.required)
        with ZipFile(io.BytesIO(self.template.render(self.row.values))) as z:
            text = "".join(etree.fromstring(z.read("word/document.xml")).itertext())
        self.assertEqual(text.count(self.row.values["@phophong"]), 3)
        self.assertIn(self.row.values["@trucban"], text)
        errors = " ".join(validate_row(DataRow(2, self.row.values | {"@phophong": ""}), self.template))
        self.assertIn("Thiếu Lãnh đạo duyệt (@phophong)", errors)
        old = read_sheet(self.write_book(lambda ws: setattr(ws["R1"], "value", "@truban")), "Du lieu")
        self.assertIn("@trucban", old.headers)
        self.template.check_columns(old.headers)

    def test_typesep_comes_from_the_app_and_defaults_to_ptp(self):
        self.assertIn("@typesep", self.template.tokens)
        self.assertNotIn("@typesep", self.template.required)
        self.assertEqual(validate_row(self.row, self.template), [])
        leader = f"Đ/c {self.row.values['@phophong']} - "
        self.assertEqual(self.template.preview_text(self.row.values).count(leader + "PTP"), 2)
        self.assertEqual(self.template.preview_text(self.row.values | app_values(True)).count(leader + "TP"), 2)
        result = export_batch(self.data, self.template, self.root, [self.row], extra=app_values(True))
        with ZipFile(Path(result["folder"]) / result["records"][0]["file"]) as z:
            text = "".join(etree.fromstring(z.read("word/document.xml")).itertext())
        self.assertNotIn("PTP", text)
        self.assertEqual(text.count(leader + "TP"), 2)

    def test_literal_tokens_in_user_data_are_not_replaced_again(self):
        template = self.custom_template()
        with ZipFile(io.BytesIO(template.render({"@laixe": "Nhóm @lit", "@lit": "7"}))) as z:
            text = "".join(etree.fromstring(z.read("word/document.xml")).itertext())
            self.assertIn("Nhóm @lit", text)

    def test_multiline_and_tabs_are_word_elements(self):
        template = self.custom_template()
        with ZipFile(io.BytesIO(template.render({"@laixe": "A\nB\tC", "@lit": "0"}))) as z:
            root = etree.fromstring(z.read("word/document.xml"))
            self.assertEqual(len(root.findall(".//w:br", NS)), 3)
            self.assertEqual(len(root.findall(".//w:tab", NS)), 3)
        self.assertIn("A\nB\tC", template.preview_text({"@laixe": "A\nB\tC", "@lit": "0"}))

    def test_range_uses_actual_excel_numbers_including_holes(self):
        def fill(ws):
            for i, v in enumerate([self.row.values[h] for h in self.data.headers], 1):
                ws.cell(5, i, v)
        data = read_sheet(self.write_book(fill), "Du lieu")
        self.assertEqual([r.number for r in data.rows], [2, 5])
        self.assertEqual([r.number for r in data.select(3, 5)], [5])
        self.assertEqual(data.select(3, 4), [])
        for bounds in [(1, 5), (5, 2), (2, 6), (2, None)]:
            with self.assertRaises(InputError):
                data.select(*bounds)

    def test_duplicate_missing_and_wrong_sheet_headers(self):
        with self.assertRaises(InputError):
            read_sheet(self.write_book(lambda ws: setattr(ws["B1"], "value", "@ngay")), "Du lieu")
        with self.assertRaises(InputError):
            self.template.check_columns(["@ngay"])
        with self.assertRaises(InputError):
            read_sheet(BASE / "templates/Book1.xlsx", "Huong dan")

    def test_formula_without_cached_result_is_an_error_not_blank(self):
        data = read_sheet(self.write_book(lambda ws: setattr(ws["P2"], "value", "=6+6")), "Du lieu")
        self.assertIn("công thức chưa có kết quả", " ".join(validate_row(data.rows[0], self.template)))

    def test_number_formats_zero_values_and_decimal_comma(self):
        def fill(ws):
            ws["A2"] = 2
            ws["A2"].number_format = "00"
            ws["G2"] = 0
            ws["P2"] = "0,5"
        data = read_sheet(self.write_book(fill), "Du lieu")
        self.assertEqual(data.rows[0].values["@ngay"], "02")
        self.assertEqual(data.rows[0].values["@tuphut"], "0")
        self.assertFalse(validate_row(data.rows[0], self.template))

    def test_invalid_dates_times_missing_values_and_nonfinite_numbers(self):
        values = self.row.values | {"@ngay": "31", "@thang": "2", "@tugio": "24", "@km": "NaN", "@laixe": ""}
        errors = " ".join(validate_row(DataRow(2, values), self.template))
        for fragment in ["không tồn tại", "0 đến 23", "không âm", "Thiếu Lái xe"]:
            self.assertIn(fragment, errors)

    def test_invalid_blocks_before_creating_folder_and_skip_is_explicit(self):
        bad = DataRow(3, self.row.values | {"@laixe": ""})
        with self.assertRaises(InputError):
            export_batch(self.data, self.template, self.root / "out", [self.row, bad])
        self.assertFalse((self.root / "out").exists())
        result = export_batch(self.data, self.template, self.root / "out", [self.row, bad], skip_invalid=True)
        self.assertEqual((result["success"], result["skipped"], result["failed"]), (1, 1, 0))
        folder = Path(result["folder"])
        self.assertEqual(len(list(folder.glob("*.docx"))), 1)
        self.assertTrue((folder / "Bao_cao.csv").read_bytes().startswith(b"\xef\xbb\xbf"))
        self.assertTrue((folder / "Bao_cao.json").is_file())

    def test_repeat_export_uses_new_directory_and_does_not_overwrite(self):
        one = export_batch(self.data, self.template, self.root, self.data.rows)
        two = export_batch(self.data, self.template, self.root, self.data.rows)
        self.assertNotEqual(one["folder"], two["folder"])
        self.assertEqual(one["success"], 1)
        self.assertEqual(two["success"], 1)

    def test_cancellation_keeps_completed_documents_and_reports_pending_rows(self):
        cancel = Event()
        rows = [self.row, DataRow(3, self.row.values.copy()), DataRow(4, self.row.values.copy())]
        result = export_batch(self.data, self.template, self.root, rows, cancel=cancel,
                              progress=lambda *_: cancel.set())
        self.assertTrue(result["cancelled"])
        self.assertEqual(result["success"], 1)
        self.assertEqual(len(result["records"]), 3)
        self.assertIn("Chưa xuất", result["records"][1]["status"])

    def test_bad_destination_fails_without_overwriting_anything(self):
        destination = self.root / "file.txt"
        destination.write_text("keep me")
        with self.assertRaises(OSError):
            export_batch(self.data, self.template, destination, self.data.rows)
        self.assertEqual(destination.read_text(), "keep me")

    def test_filename_safety(self):
        self.assertEqual(safe_filename('a/b:c?d*<>|"'), "a_b_c_d_____")
        self.assertEqual(safe_filename("CON"), "_CON")
        self.assertEqual(safe_filename("  .  "), "Lenh_dieu_xe")

    def test_wps_style_order_is_fixed_for_microsoft_word(self):
        # WPS writes <w:uiPriority> after <w:qFormat>; Word then reports "unreadable content".
        result = self.template.render({key: "1" for key in self.template.required})
        with ZipFile(io.BytesIO(result)) as z:
            styles = etree.fromstring(z.read("word/styles.xml"))
        for style in styles.iterfind("w:style", NS):
            tags = [etree.QName(n).localname for n in style]
            if "uiPriority" in tags:
                for later in ("semiHidden", "unhideWhenUsed", "qFormat"):
                    if later in tags:
                        self.assertLess(tags.index("uiPriority"), tags.index(later), tags)


if __name__ == "__main__":
    unittest.main()
