#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""test_check_book.py — тесты для check_book.py.

Запуск: python -m unittest discover -s em4_build/tests -v
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

CHECK_SCRIPT = Path(__file__).parent.parent / "check_book.py"

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def build_clean_book(path: Path) -> None:
    """Создаёт минимальную корректную книгу."""
    ct = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""
    
    wb = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="{NS}" xmlns:r="{NS_R}">
<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""
    
    rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{NS_REL}">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"""
    
    styles = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="{NS}">
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>
</styleSheet>"""
    
    sheet = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}">
<dimension ref="A1:B2"/>
<cols><col min="1" max="2" width="10"/></cols>
<sheetData>
<row r="1" spans="1:2"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>
<row r="2" spans="1:2"><c r="A2"><v>3</v></c><c r="B2"><v>4</v></c></row>
</sheetData>
</worksheet>"""
    
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct)
        zf.writestr("xl/workbook.xml", wb)
        zf.writestr("xl/_rels/workbook.xml.rels", rels)
        zf.writestr("xl/styles.xml", styles)
        zf.writestr("xl/worksheets/sheet1.xml", sheet)


def run_check(path: Path) -> tuple[int, str]:
    r = subprocess.run(
        [sys.executable, str(CHECK_SCRIPT), str(path)],
        capture_output=True, text=True, encoding="utf-8",
    )
    return r.returncode, r.stdout + r.stderr


class TestCheckBook(unittest.TestCase):
    
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
    
    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)
    
    def test_clean_book(self):
        """Чистая книга → код 0."""
        p = Path(self.tmp) / "clean.xlsm"
        build_clean_book(p)
        code, out = run_check(p)
        self.assertEqual(code, 0, out)
        self.assertIn("OK", out)
        self.assertIn("нарушений 0", out)
    
    def test_broken_archive(self):
        """Повреждённый архив → код 1."""
        p = Path(self.tmp) / "broken.xlsm"
        p.write_bytes(b"not a zip file")
        code, out = run_check(p)
        self.assertEqual(code, 1, out)
        self.assertIn("ОШИБКА", out)
    
    def test_broken_xml(self):
        """Битый XML → код 1."""
        p = Path(self.tmp) / "bad_xml.xlsm"
        build_clean_book(p)
        # Ломаем XML
        with zipfile.ZipFile(p, "a") as zf:
            zf.writestr("xl/worksheets/sheet1.xml", "<worksheet><unclosed>")
        code, out = run_check(p)
        self.assertEqual(code, 1, out)
        self.assertIn("sheet1.xml", out)
    
    def test_row_order(self):
        """Строки не по порядку → код 1."""
        p = Path(self.tmp) / "row_order.xlsm"
        build_clean_book(p)
        sheet = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}">
<dimension ref="A1:A2"/>
<sheetData>
<row r="2"><c r="A2"><v>2</v></c></row>
<row r="1"><c r="A1"><v>1</v></c></row>
</sheetData>
</worksheet>"""
        with zipfile.ZipFile(p, "a") as zf:
            zf.writestr("xl/worksheets/sheet1.xml", sheet)
        code, out = run_check(p)
        self.assertEqual(code, 1, out)
        self.assertIn("строка 1 — не по возрастанию", out)
    
    def test_cell_order(self):
        """Ячейки не по порядку → код 1."""
        p = Path(self.tmp) / "cell_order.xlsm"
        build_clean_book(p)
        sheet = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}">
<dimension ref="A1:B1"/>
<sheetData>
<row r="1" spans="1:2"><c r="B1"><v>2</v></c><c r="A1"><v>1</v></c></row>
</sheetData>
</worksheet>"""
        with zipfile.ZipFile(p, "a") as zf:
            zf.writestr("xl/worksheets/sheet1.xml", sheet)
        code, out = run_check(p)
        self.assertEqual(code, 1, out)
        self.assertIn("колонки не по возрастанию", out)
    
    def test_style_out_of_range(self):
        """c/@s >= числа cellXfs → код 1."""
        p = Path(self.tmp) / "style.xlsm"
        build_clean_book(p)
        sheet = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}">
<dimension ref="A1"/>
<sheetData>
<row r="1"><c r="A1" s="5"><v>1</v></c></row>
</sheetData>
</worksheet>"""
        with zipfile.ZipFile(p, "a") as zf:
            zf.writestr("xl/worksheets/sheet1.xml", sheet)
        code, out = run_check(p)
        self.assertEqual(code, 1, out)
        self.assertIn("стиль 5", out)
    
    def test_cols_after_sheetdata(self):
        """<cols> после <sheetData> → код 1."""
        p = Path(self.tmp) / "cols_order.xlsm"
        build_clean_book(p)
        sheet = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}">
<dimension ref="A1"/>
<sheetData>
<row r="1"><c r="A1"><v>1</v></c></row>
</sheetData>
<cols><col min="1" max="1" width="10"/></cols>
</worksheet>"""
        with zipfile.ZipFile(p, "a") as zf:
            zf.writestr("xl/worksheets/sheet1.xml", sheet)
        code, out = run_check(p)
        self.assertEqual(code, 1, out)
        self.assertIn("<cols> после <sheetData>", out)
    
    def test_dimension_too_small(self):
        """dimension меньше данных → код 1."""
        p = Path(self.tmp) / "dimension.xlsm"
        build_clean_book(p)
        sheet = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}">
<dimension ref="A1:A1"/>
<sheetData>
<row r="1"><c r="A1"><v>1</v></c></row>
<row r="5"><c r="A5"><v>5</v></c></row>
</sheetData>
</worksheet>"""
        with zipfile.ZipFile(p, "a") as zf:
            zf.writestr("xl/worksheets/sheet1.xml", sheet)
        code, out = run_check(p)
        self.assertEqual(code, 1, out)
        self.assertIn("dimension", out)
    
    def test_inline_list_too_long(self):
        """inline-список > 255 → код 1."""
        p = Path(self.tmp) / "dv_long.xlsm"
        build_clean_book(p)
        long_list = ",".join([f"value{i}" for i in range(50)])  # ~300 символов
        sheet = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}">
<dimension ref="A1"/>
<sheetData>
<row r="1"><c r="A1"><v>1</v></c></row>
</sheetData>
<dataValidation type="list" sqref="A1">
<formula1>"{long_list}"</formula1>
</dataValidation>
</worksheet>"""
        with zipfile.ZipFile(p, "a") as zf:
            zf.writestr("xl/worksheets/sheet1.xml", sheet)
        code, out = run_check(p)
        self.assertEqual(code, 1, out)
        self.assertIn("inline-список", out)
        self.assertIn("> 255", out)


if __name__ == "__main__":
    unittest.main()
