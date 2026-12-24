#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""test_fix_dv.py — тесты для fix_dv.py.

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

FIX_SCRIPT = Path(__file__).parent.parent / "fix_dv.py"
CHECK_SCRIPT = Path(__file__).parent.parent / "check_book.py"

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def build_book_with_dv(path: Path, list_content: str, sqref: str = "A1") -> None:
    """Создаёт книгу с правилом проверки данных."""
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
<dimension ref="A1"/>
<sheetFormatPr defaultRowHeight="15"/>
<sheetData>
<row r="1" spans="1:1"><c r="A1"><v>1</v></c></row>
</sheetData>
<dataValidation type="list" sqref="{sqref}">
<formula1>"{list_content}"</formula1>
</dataValidation>
</worksheet>"""
    
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct)
        zf.writestr("xl/workbook.xml", wb)
        zf.writestr("xl/_rels/workbook.xml.rels", rels)
        zf.writestr("xl/styles.xml", styles)
        zf.writestr("xl/worksheets/sheet1.xml", sheet)


def run_fix(src: Path, dst: Path) -> tuple[int, str]:
    r = subprocess.run(
        [sys.executable, str(FIX_SCRIPT), str(src), str(dst)],
        capture_output=True, text=True, encoding="utf-8",
    )
    return r.returncode, r.stdout + r.stderr


def run_check(path: Path) -> tuple[int, str]:
    r = subprocess.run(
        [sys.executable, str(CHECK_SCRIPT), str(path)],
        capture_output=True, text=True, encoding="utf-8",
    )
    return r.returncode, r.stdout + r.stderr


class TestFixDv(unittest.TestCase):
    
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
    
    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)
    
    def test_fix_long_list(self):
        """Книга со списком 300 символов → после fix_dv проходит check_book."""
        # Создаём список ~300 символов
        values = [f"val{i:03d}" for i in range(50)]  # 50 * 6 = 300 символов
        long_list = ",".join(values)
        self.assertGreater(len(long_list), 255)
        
        src = Path(self.tmp) / "src.xlsm"
        dst = Path(self.tmp) / "dst.xlsm"
        build_book_with_dv(src, long_list)
        
        # Проверяем, что исходная книга имеет нарушение
        code, out = run_check(src)
        self.assertEqual(code, 1, f"Expected source to have errors: {out}")
        self.assertIn("inline-список", out)
        
        # Чиним
        code, out = run_fix(src, dst)
        self.assertEqual(code, 0, f"fix_dv failed: {out}")
        
        # Проверяем результат
        code, out = run_check(dst)
        self.assertEqual(code, 0, f"Fixed book still has errors: {out}")
        
        # Проверяем, что появилась скрытая колонка
        with zipfile.ZipFile(dst) as zf:
            sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            self.assertIn("hidden=\"1\"", sheet_xml)
            
            # Проверяем, что formula1 стал диапазоном
            self.assertIn("$B$2:$B$", sheet_xml)
            
            # Проверяем, что значения записаны
            self.assertIn("inlineStr", sheet_xml)
    
    def test_short_list_unchanged(self):
        """Книга со списком 200 символов → ничего не меняется."""
        # Создаём список ~200 символов
        values = [f"v{i}" for i in range(40)]  # ~200 символов
        short_list = ",".join(values)
        self.assertLess(len(short_list), 255)
        
        src = Path(self.tmp) / "src.xlsm"
        dst = Path(self.tmp) / "dst.xlsm"
        build_book_with_dv(src, short_list)
        
        # Читаем исходный лист
        with zipfile.ZipFile(src) as zf:
            original_sheet = zf.read("xl/worksheets/sheet1.xml")
        
        # Чиним
        code, out = run_fix(src, dst)
        self.assertEqual(code, 0, f"fix_dv failed: {out}")
        
        # Проверяем, что лист не изменился
        with zipfile.ZipFile(dst) as zf:
            fixed_sheet = zf.read("xl/worksheets/sheet1.xml")
        
        self.assertEqual(original_sheet, fixed_sheet, "Sheet should not change for short list")
    
    def test_compress_sqref(self):
        """sqref из 230 адресов → сжимается до диапазонов."""
        # Создаём sqref из 230 последовательных адресов
        addresses = " ".join([f"A{i}" for i in range(1, 231)])
        
        # Создаём список ~300 символов
        values = [f"val{i:03d}" for i in range(50)]
        long_list = ",".join(values)
        
        src = Path(self.tmp) / "src.xlsm"
        dst = Path(self.tmp) / "dst.xlsm"
        build_book_with_dv(src, long_list, sqref=addresses)
        
        # Чиним
        code, out = run_fix(src, dst)
        self.assertEqual(code, 0, f"fix_dv failed: {out}")
        
        # Проверяем, что sqref сжался
        with zipfile.ZipFile(dst) as zf:
            sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            # Должен быть диапазон A1:A230, а не 230 отдельных адресов
            self.assertIn('sqref="A1:A230"', sheet_xml)


if __name__ == "__main__":
    unittest.main()
