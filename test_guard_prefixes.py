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

# ── Общие фрагменты XML ──────────────────────────────────────

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_XR = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
RT_WS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"

DEFAULT_SHEET = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}" xmlns:r="{NS_R}" xmlns:xr="{NS_XR}"
           xr:uid="{{12345678-1234-1234-1234-123456789012}}">
<sheetData/>
</worksheet>"""

DEFAULT_WB = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="{NS}" xmlns:r="{NS_R}">
<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""

DEFAULT_WB_RELS = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{NS_REL}">
<Relationship Id="rId1" Type="{RT_WS}" Target="worksheets/sheet1.xml"/>
</Relationships>"""

DEFAULT_CT = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""


# ── Помощники ────────────────────────────────────────────────

def build_xlsx(
    path: Path,
    *,
    sheet_xml: str = DEFAULT_SHEET,
    wb_xml: str = DEFAULT_WB,
    wb_rels: str = DEFAULT_WB_RELS,
    ct: str = DEFAULT_CT,
    extra_parts: dict[str, bytes | str] | None = None,
) -> None:
    """Создаёт xlsx с произвольным набором частей."""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        if extra_parts:
            for name, data in extra_parts.items():
                if isinstance(data, str):
                    data = data.encode("utf-8")
                zf.writestr(name, data)


def run_guard(path: Path) -> tuple[int, str]:
    r = subprocess.run(
        [sys.executable, str(GUARD_SCRIPT), str(path)],
        capture_output=True, text=True, encoding="utf-8",
    )
    return r.returncode, r.stdout + r.stderr


# ── Тесты ────────────────────────────────────────────────────

class TestGuardPrefixes(unittest.TestCase):

    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    # ── KOD-01 (базовые, должны остаться зелёными) ──────────

    def test_ok(self):
        p = Path(self.tmp) / "ok.xlsx"
        build_xlsx(p)
        code, out = run_guard(p)
        self.assertEqual(code, 0, out)
        self.assertIn("ИТОГО ok.xlsx: OK", out)
        self.assertNotIn("FAIL", out)

    def test_ignorable_undeclared(self):
        sheet = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}" xmlns:r="{NS_R}"
           xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
           xmlns:xr="{NS_XR}"
           mc:Ignorable="x14ac xr2 xr3"
           xr:uid="{{12345678-1234-1234-1234-123456789012}}">
<sheetData/>
</worksheet>"""
        p = Path(self.tmp) / "ignorable.xlsx"
        build_xlsx(p, sheet_xml=sheet)
        code, out = run_guard(p)
        self.assertEqual(code, 1, out)
        self.assertIn("FAIL", out)
        self.assertTrue(any(t in out for t in ("x14ac", "xr2", "xr3")), out)
        self.assertIn("sheet1.xml", out)
        self.assertIn("undeclared prefixes in mc:Ignorable", out)
        self.assertIn("ИТОГО ignorable.xlsx: FAIL", out)

    def test_ignorable_missing(self):
        p = Path(self.tmp) / "no_ignorable.xlsx"
        build_xlsx(p)
        code, out = run_guard(p)
        self.assertEqual(code, 0, out)
        self.assertIn("ИТОГО no_ignorable.xlsx: OK", out)
        self.assertNotIn("FAIL", out)

    def test_rid_without_rels(self):
        rels = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{NS_REL}">
</Relationships>"""
        p = Path(self.tmp) / "no_rels.xlsx"
        build_xlsx(p, wb_rels=rels)
        code, out = run_guard(p)
        self.assertEqual(code, 1, out)
        self.assertIn("FAIL", out)
        self.assertIn("rId1", out)
        self.assertIn("ИТОГО no_rels.xlsx: FAIL", out)

    def test_duplicate_uid(self):
        s1 = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}" xmlns:xr="{NS_XR}"
           xr:uid="{{DUP-1234-1234-1234-123456789012}}">
<sheetData/>
</worksheet>"""
        s2 = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}" xmlns:xr="{NS_XR}"
           xr:uid="{{DUP-1234-1234-1234-123456789012}}">
<sheetData/>
</worksheet>"""
        wb = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="{NS}" xmlns:r="{NS_R}">
<sheets>
  <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  <sheet name="Sheet2" sheetId="2" r:id="rId2"/>
</sheets>
</workbook>"""
        rels = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{NS_REL}">
<Relationship Id="rId1" Type="{RT_WS}" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="{RT_WS}" Target="worksheets/sheet2.xml"/>
</Relationships>"""
        ct = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""
        p = Path(self.tmp) / "dup_uid.xlsx"
        with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", ct)
            zf.writestr("xl/workbook.xml", wb)
            zf.writestr("xl/_rels/workbook.xml.rels", rels)
            zf.writestr("xl/worksheets/sheet1.xml", s1)
            zf.writestr("xl/worksheets/sheet2.xml", s2)
        code, out = run_guard(p)
        self.assertEqual(code, 1, out)
        self.assertIn("duplicate", out.lower())
        self.assertIn("ИТОГО dup_uid.xlsx: FAIL", out)

    def test_broken_xml(self):
        broken = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}" xmlns:xr="{NS_XR}"
           xr:uid="{{12345678-1234-1234-1234-123456789012}}">
<sheetData>
"""
        p = Path(self.tmp) / "broken.xlsx"
        build_xlsx(p, sheet_xml=broken)
        code, out = run_guard(p)
        self.assertEqual(code, 1, out)
        self.assertIn("XML parse error", out)
        self.assertIn("ИТОГО broken.xlsx: FAIL", out)

    # ── KOD-03 (новые проверки) ──────────────────────────────

    def test_worksheet_order(self):
        """pageMargins перед sheetData — нарушение порядка."""
        sheet = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}" xmlns:xr="{NS_XR}"
           xr:uid="{{12345678-1234-1234-1234-123456789012}}">
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<sheetData/>
</worksheet>"""
        p = Path(self.tmp) / "order.xlsx"
        build_xlsx(p, sheet_xml=sheet)
        code, out = run_guard(p)
        self.assertEqual(code, 1, out)
        self.assertIn("out of order", out)
        self.assertIn("sheetData", out)
        self.assertIn("pageMargins", out)
        self.assertIn("ИТОГО order.xlsx: FAIL", out)

    def test_shared_strings_count(self):
        """count=10, но фактически 1 ячейка t="s"."""
        ss = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="{NS}" count="10" uniqueCount="1">
<si><t>Hello</t></si>
</sst>"""
        sheet = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}" xmlns:xr="{NS_XR}"
           xr:uid="{{12345678-1234-1234-1234-123456789012}}">
<sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c></row>
</sheetData>
</worksheet>"""
        ct = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>"""
        wb_rels = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{NS_REL}">
<Relationship Id="rId1" Type="{RT_WS}" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>"""
        p = Path(self.tmp) / "ss_count.xlsx"
        build_xlsx(p, sheet_xml=sheet, wb_rels=wb_rels, ct=ct,
                   extra_parts={"xl/sharedStrings.xml": ss})
        code, out = run_guard(p)
        self.assertEqual(code, 1, out)
        self.assertIn("count=10", out)
        self.assertIn("ИТОГО ss_count.xlsx: FAIL", out)

    def test_long_sheet_name(self):
        """Имя листа длиннее 31 символа."""
        long_name = "A" * 32
        wb = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="{NS}" xmlns:r="{NS_R}">
<sheets><sheet name="{long_name}" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""
        p = Path(self.tmp) / "long_name.xlsx"
        build_xlsx(p, wb_xml=wb)
        code, out = run_guard(p)
        self.assertEqual(code, 1, out)
        self.assertIn("too long", out)
        self.assertIn("32 > 31", out)
        self.assertIn("ИТОГО long_name.xlsx: FAIL", out)

    def test_cell_address_defined_name(self):
        """definedName с именем, похожим на адрес ячейки."""
        wb = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="{NS}" xmlns:r="{NS_R}">
<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
<definedNames>
<definedName name="A1">Sheet1!$B$1</definedName>
</definedNames>
</workbook>"""
        p = Path(self.tmp) / "cell_name.xlsx"
        build_xlsx(p, wb_xml=wb)
        code, out = run_guard(p)
        self.assertEqual(code, 1, out)
        self.assertIn("looks like a cell address", out)
        self.assertIn("A1", out)
        self.assertIn("ИТОГО cell_name.xlsx: FAIL", out)

    def test_warn_zero_uid_still_ok(self):
        """Нулевой xr:uid — WARN, код возврата 0."""
        sheet = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS}" xmlns:xr="{NS_XR}"
           xr:uid="{{00000000-0000-0000-0000-000000000000}}">
<sheetData/>
</worksheet>"""
        p = Path(self.tmp) / "zero_uid.xlsx"
        build_xlsx(p, sheet_xml=sheet)
        code, out = run_guard(p)
        self.assertEqual(code, 0, f"Expected 0 (WARN only), got {code}: {out}")
        self.assertIn("WARN", out)
        self.assertIn("empty or zero xr:uid", out)
        self.assertIn("ИТОГО zero_uid.xlsx: OK", out)


if __name__ == "__main__":
    unittest.main()
