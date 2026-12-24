#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""test_guard_prefixes.py — тесты для guard_prefixes.py

Запуск: python -m unittest test_guard_prefixes -v

Фикстуры создаются через zipfile во временном каталоге.
Бинарников в репозитории нет.
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path


GUARD_SCRIPT = Path(__file__).parent / "guard_prefixes.py"


def create_minimal_xlsx(path: Path, sheet_xml: str = None, workbook_xml: str = None, 
                        workbook_rels: str = None, content_types: str = None) -> None:
    """Создаёт минимальный xlsx файл с одним листом."""
    
    if sheet_xml is None:
        sheet_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
           xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
           xr:uid="{12345678-1234-1234-1234-123456789012}">
<sheetData/>
</worksheet>'''
    
    if workbook_xml is None:
        workbook_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>
<sheet name="Sheet1" sheetId="1" r:id="rId1"/>
</sheets>
</workbook>'''
    
    if workbook_rels is None:
        workbook_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>'''
    
    if content_types is None:
        content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>'''
    
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types.encode('utf-8'))
        zf.writestr("xl/workbook.xml", workbook_xml.encode('utf-8'))
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels.encode('utf-8'))
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml.encode('utf-8'))


def run_guard(file_path: Path) -> tuple[int, str]:
    """Запускает guard_prefixes.py и возвращает (код возврата, вывод)."""
    result = subprocess.run(
        [sys.executable, str(GUARD_SCRIPT), str(file_path)],
        capture_output=True,
        text=True,
        encoding='utf-8'
    )
    return result.returncode, result.stdout + result.stderr


class TestGuardPrefixes(unittest.TestCase):
    
    def setUp(self):
        """Создаёт временный каталог для фикстур."""
        self.temp_dir = tempfile.mkdtemp()
    
    def tearDown(self):
        """Удаляет временный каталог."""
        shutil.rmtree(self.temp_dir, ignore_errors=True)
    
    def test_ok(self):
        """Корректный минимальный xlsx должен пройти проверку."""
        xlsx_path = Path(self.temp_dir) / "ok.xlsx"
        create_minimal_xlsx(xlsx_path)
        
        code, output = run_guard(xlsx_path)
        self.assertEqual(code, 0, f"Expected OK (code 0) but got code {code}: {output}")
        self.assertIn("OK", output)
        self.assertIn("ИТОГО ok.xlsx: OK", output)
        self.assertNotIn("FAIL", output)
    
    def test_ignorable_undeclared(self):
        """mc:Ignorable с необъявленным префиксом должен упасть."""
        # Объявляем xmlns:xr, но НЕ объявляем x14ac, xr2, xr3
        # В mc:Ignorable указываем x14ac xr2 xr3 (все необъявлены)
        sheet_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
           xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
           xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
           mc:Ignorable="x14ac xr2 xr3"
           xr:uid="{12345678-1234-1234-1234-123456789012}">
<sheetData/>
</worksheet>'''
        
        xlsx_path = Path(self.temp_dir) / "ignorable.xlsx"
        create_minimal_xlsx(xlsx_path, sheet_xml=sheet_xml)
        
        code, output = run_guard(xlsx_path)
        self.assertEqual(code, 1, f"Expected FAIL (code 1) but got code {code}: {output}")
        self.assertIn("FAIL", output)
        # Должно упомянуть хотя бы один из необъявленных префиксов
        self.assertTrue(
            any(prefix in output for prefix in ["x14ac", "xr2", "xr3"]),
            f"Expected undeclared prefix in output: {output}"
        )
        self.assertIn("sheet1.xml", output)
        self.assertIn("undeclared prefixes in mc:Ignorable", output)
        self.assertIn("ИТОГО ignorable.xlsx: FAIL", output)
    
    def test_ignorable_missing(self):
        """Атрибут mc:Ignorable отсутствует -> OK, код 0."""
        # Нет mc:Ignorable, всё остальное корректно
        sheet_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
           xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
           xr:uid="{12345678-1234-1234-1234-123456789012}">
<sheetData/>
</worksheet>'''
        
        xlsx_path = Path(self.temp_dir) / "no_ignorable.xlsx"
        create_minimal_xlsx(xlsx_path, sheet_xml=sheet_xml)
        
        code, output = run_guard(xlsx_path)
        self.assertEqual(code, 0, f"Expected OK (code 0) but got code {code}: {output}")
        self.assertIn("OK", output)
        self.assertIn("ИТОГО no_ignorable.xlsx: OK", output)
        self.assertNotIn("FAIL", output)
    
    def test_rid_without_rels(self):
        """Лист с r:id без соответствующего Relationship в .rels должен упасть."""
        # workbook.xml.rels пустой, нет Relationship для rId1
        workbook_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>'''
        
        xlsx_path = Path(self.temp_dir) / "no_rels.xlsx"
        create_minimal_xlsx(xlsx_path, workbook_rels=workbook_rels)
        
        code, output = run_guard(xlsx_path)
        self.assertEqual(code, 1, f"Expected FAIL (code 1) but got code {code}: {output}")
        self.assertIn("FAIL", output)
        self.assertIn("rId1", output)
        self.assertIn("ИТОГО no_rels.xlsx: FAIL", output)
    
    def test_duplicate_uid(self):
        """Два листа с одинаковым xr:uid должны упасть."""
        sheet1_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
           xr:uid="{DUPLICATE-UID-1234-1234-123456789012}">
<sheetData/>
</worksheet>'''
        
        sheet2_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
           xr:uid="{DUPLICATE-UID-1234-1234-123456789012}">
<sheetData/>
</worksheet>'''
        
        workbook_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>
<sheet name="Sheet1" sheetId="1" r:id="rId1"/>
<sheet name="Sheet2" sheetId="2" r:id="rId2"/>
</sheets>
</workbook>'''
        
        workbook_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>'''
        
        content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>'''
        
        xlsx_path = Path(self.temp_dir) / "duplicate_uid.xlsx"
        with zipfile.ZipFile(xlsx_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types.encode('utf-8'))
            zf.writestr("xl/workbook.xml", workbook_xml.encode('utf-8'))
            zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels.encode('utf-8'))
            zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml.encode('utf-8'))
            zf.writestr("xl/worksheets/sheet2.xml", sheet2_xml.encode('utf-8'))
        
        code, output = run_guard(xlsx_path)
        self.assertEqual(code, 1, f"Expected FAIL (code 1) but got code {code}: {output}")
        self.assertIn("FAIL", output)
        self.assertIn("duplicate", output.lower())
        self.assertIn("ИТОГО duplicate_uid.xlsx: FAIL", output)
    
    def test_broken_xml(self):
        """Битый XML в части должен упасть."""
        # Незакрытый тег sheetData
        broken_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
           xr:uid="{12345678-1234-1234-1234-123456789012}">
<sheetData>
<!-- Missing closing tag -->
'''
        
        xlsx_path = Path(self.temp_dir) / "broken.xlsx"
        create_minimal_xlsx(xlsx_path, sheet_xml=broken_xml)
        
        code, output = run_guard(xlsx_path)
        self.assertEqual(code, 1, f"Expected FAIL (code 1) but got code {code}: {output}")
        self.assertIn("FAIL", output)
        self.assertIn("XML parse error", output)
        self.assertIn("ИТОГО broken.xlsx: FAIL", output)


if __name__ == "__main__":
    unittest.main()
