#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""guard_prefixes.py — проверка целостности xlsx/xlsm файлов.

Проверки:
1. Все части .xml и .rels разбираются
2. Префиксы из mc:Ignorable объявлены в области видимости
3. r:id листов разрешаются в соответствующие .rels
4. xr:uid листов уникальны и не нулевые

Запуск: python guard_prefixes.py <файл.xlsx|.xlsm> [<файл> ...]
Возврат: 0 — все OK, 1 — есть FAIL
"""
from __future__ import annotations

import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


def check_xml_parsable(data: bytes) -> str | None:
    """Проверяет, что XML разбирается."""
    try:
        ET.fromstring(data)
        return None
    except ET.ParseError as e:
        return str(e)


def extract_declared_prefixes(xml_text: str) -> set[str]:
    """Извлекает все объявленные namespace prefixes из XML текста."""
    prefixes = set()
    # Ищем xmlns:prefix="..."
    for match in re.finditer(r'xmlns:([a-zA-Z_][\w.-]*)=', xml_text):
        prefixes.add(match.group(1))
    return prefixes


def extract_ignorable_prefixes(xml_text: str) -> set[str]:
    """Извлекает префиксы из mc:Ignorable атрибута."""
    # Ищем mc:Ignorable="prefix1 prefix2 ..." или Ignorable="..."
    match = re.search(r'(?:mc:)?Ignorable="([^"]+)"', xml_text)
    if match:
        return set(match.group(1).split())
    return set()


def check_ignorable_in_part(zf: zipfile.ZipFile, part: str) -> list[str]:
    """Проверяет mc:Ignorable в одной части."""
    errors = []
    try:
        data = zf.read(part)
        xml_text = data.decode('utf-8')
        
        ignorable = extract_ignorable_prefixes(xml_text)
        if ignorable:
            declared = extract_declared_prefixes(xml_text)
            missing = ignorable - declared
            if missing:
                errors.append(f"undeclared prefixes in mc:Ignorable: {', '.join(sorted(missing))}")
    except Exception as e:
        errors.append(f"error reading: {e}")
    
    return errors


def check_workbook_rids(zf: zipfile.ZipFile) -> list[str]:
    """Проверяет r:id из workbook.xml."""
    errors = []
    
    try:
        wb_data = zf.read("xl/workbook.xml")
        wb_text = wb_data.decode('utf-8')
        
        # Ищем все r:id="..." в sheet элементах
        for match in re.finditer(r'<sheet\b[^>]*\br:id="([^"]+)"', wb_text):
            rid = match.group(1)
            
            # Проверяем наличие .rels
            rels_path = "xl/_rels/workbook.xml.rels"
            if rels_path not in zf.namelist():
                errors.append(f"missing workbook.xml.rels for r:id={rid}")
            else:
                rels_data = zf.read(rels_path)
                rels_text = rels_data.decode('utf-8')
                
                # Ищем Relationship с этим Id
                if f'Id="{rid}"' not in rels_text:
                    errors.append(f"r:id={rid} not found in workbook.xml.rels")
                else:
                    # Извлекаем Target
                    target_match = re.search(rf'Id="{rid}"[^>]*Target="([^"]+)"', rels_text)
                    if target_match:
                        target = target_match.group(1)
                        full_target = f"xl/{target}" if not target.startswith("/") else target.lstrip("/")
                        if full_target not in zf.namelist():
                            errors.append(f"target {full_target} for r:id={rid} not found")
    
    except KeyError:
        errors.append("xl/workbook.xml not found")
    except Exception as e:
        errors.append(f"error: {e}")
    
    return errors


def check_xr_uids(zf: zipfile.ZipFile) -> list[str]:
    """Проверяет xr:uid в листах."""
    errors = []
    uids = {}
    
    for name in zf.namelist():
        if re.match(r'xl/worksheets/sheet\d+\.xml$', name):
            try:
                data = zf.read(name)
                xml_text = data.decode('utf-8')
                
                # Ищем xr:uid="..."
                uid_match = re.search(r'xr:uid="([^"]*)"', xml_text)
                
                if not uid_match:
                    errors.append(f"{name}: missing xr:uid")
                else:
                    uid = uid_match.group(1)
                    if not uid.strip() or uid == "{00000000-0000-0000-0000-000000000000}":
                        errors.append(f"{name}: empty or zero xr:uid")
                    else:
                        if uid in uids:
                            errors.append(f"{name}: duplicate xr:uid={uid} (also in {uids[uid]})")
                        else:
                            uids[uid] = name
            except Exception as e:
                errors.append(f"{name}: error reading: {e}")
    
    return errors


def check_file(filepath: Path) -> tuple[bool, list[str]]:
    """Проверяет один файл. Возвращает (ok, errors)."""
    errors = []
    
    try:
        with zipfile.ZipFile(filepath) as zf:
            # 1. Проверяем все XML части
            for name in zf.namelist():
                if name.endswith(".xml") or name.endswith(".rels"):
                    data = zf.read(name)
                    err = check_xml_parsable(data)
                    if err:
                        errors.append(f"{name}: XML parse error: {err}")
                    else:
                        # 2. Проверяем mc:Ignorable
                        if name.endswith(".xml"):
                            ign_errors = check_ignorable_in_part(zf, name)
                            for err in ign_errors:
                                errors.append(f"{name}: {err}")
            
            # 3. Проверяем r:id в workbook
            rid_errors = check_workbook_rids(zf)
            for err in rid_errors:
                errors.append(f"xl/workbook.xml: {err}")
            
            # 4. Проверяем xr:uid
            uid_errors = check_xr_uids(zf)
            for err in uid_errors:
                errors.append(err)
    
    except zipfile.BadZipFile as e:
        errors.append(f"not a valid zip file: {e}")
    except Exception as e:
        errors.append(f"unexpected error: {e}")
    
    return len(errors) == 0, errors


def main() -> int:
    if len(sys.argv) < 2:
        print("Usage: python guard_prefixes.py <file.xlsx|.xlsm> [<file> ...]", file=sys.stderr)
        return 2
    
    all_ok = True
    for filepath_str in sys.argv[1:]:
        filepath = Path(filepath_str)
        if not filepath.exists():
            print(f"FAIL  {filepath}: file not found")
            print(f"ИТОГО {filepath.name}: FAIL, нарушений 1")
            all_ok = False
            continue
        
        ok, errors = check_file(filepath)
        if ok:
            print(f"OK    {filepath.name}")
            print(f"ИТОГО {filepath.name}: OK")
        else:
            all_ok = False
            for err in errors:
                print(f"FAIL  {filepath.name}: {err}")
            print(f"ИТОГО {filepath.name}: FAIL, нарушений {len(errors)}")
    
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
