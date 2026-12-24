#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""check_book.py — проверка книги Excel (.xlsx/.xlsm).

Проверки:
1. Архив: zipfile.testzip() — повреждение
2. XML: каждый xl/worksheets/sheetN.xml разбирается ElementTree.fromstring
3. Порядок строк: row/@r строго возрастают, без дублей
4. Порядок ячеек в строке: @r ячеек по возрастанию колонок, без дублей
5. Стили: c/@s меньше числа cellXfs в xl/styles.xml
6. Колонки: элемент <cols> идёт до <sheetData>
7. Габарит: <dimension ref> не меньше фактических данных листа
8. Проверки данных:
   - встроенный список > 255 символов → нарушение
   - sqref/formula1 на другой лист → нарушение
   - sqref > 40 адресов → предупреждение

Запуск: python em4_build/check_book.py <книга.xlsm> [ещё книги...]
Код возврата: 0 — нет нарушений, 1 — есть нарушения
"""
from __future__ import annotations

import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


def check_archive_integrity(filepath: Path) -> list[str]:
    """Проверка 1: целостность архива."""
    errors = []
    try:
        with zipfile.ZipFile(filepath) as zf:
            bad = zf.testzip()
            if bad:
                errors.append(f"архив повреждён: {bad}")
    except zipfile.BadZipFile as e:
        errors.append(f"не является zip-архивом: {e}")
    return errors


def check_xml_parsable(zf: zipfile.ZipFile) -> list[str]:
    """Проверка 2: XML разбирается."""
    errors = []
    for name in zf.namelist():
        if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
            try:
                data = zf.read(name)
                ET.fromstring(data)
            except ET.ParseError as e:
                errors.append(f"{name}: XML не разбирается: {e}")
    return errors


def check_row_order(zf: zipfile.ZipFile) -> list[str]:
    """Проверка 3: порядок строк (row/@r возрастают)."""
    errors = []
    for name in zf.namelist():
        if not (name.startswith("xl/worksheets/sheet") and name.endswith(".xml")):
            continue
        try:
            root = ET.fromstring(zf.read(name))
            prev_r = -1
            for row in root.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row"):
                r_str = row.get("r")
                if not r_str:
                    continue
                try:
                    r = int(r_str)
                except ValueError:
                    errors.append(f"{name}: строка {r_str} — нечисловой @r")
                    continue
                if r <= prev_r:
                    errors.append(f"{name}: строка {r} — не по возрастанию (после {prev_r})")
                prev_r = r
        except ET.ParseError:
            pass  # уже отмечено
    return errors


def column_from_cell_ref(ref: str) -> str:
    """Извлекает колонку из ссылки на ячейку (A1 -> A, AA100 -> AA)."""
    m = re.match(r"^([A-Z]+)", ref)
    return m.group(1) if m else ""


def column_to_number(col: str) -> int:
    """Колонка в число (A=1, Z=26, AA=27)."""
    num = 0
    for c in col:
        num = num * 26 + (ord(c) - ord('A') + 1)
    return num


def check_cell_order(zf: zipfile.ZipFile) -> list[str]:
    """Проверка 4: порядок ячеек в строке (@r по возрастанию колонок)."""
    errors = []
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    for name in zf.namelist():
        if not (name.startswith("xl/worksheets/sheet") and name.endswith(".xml")):
            continue
        try:
            root = ET.fromstring(zf.read(name))
            for row in root.findall(f".//{ns}row"):
                r_str = row.get("r", "?")
                prev_col_num = -1
                for c in row.findall(f"{ns}c"):
                    ref = c.get("r", "")
                    if not ref:
                        continue
                    col = column_from_cell_ref(ref)
                    if not col:
                        continue
                    col_num = column_to_number(col)
                    if col_num <= prev_col_num:
                        errors.append(f"{name}: строка {r_str} — колонки не по возрастанию")
                        break  # одно нарушение на строку
                    prev_col_num = col_num
        except ET.ParseError:
            pass
    return errors


def check_styles(zf: zipfile.ZipFile) -> list[str]:
    """Проверка 5: c/@s меньше числа cellXfs."""
    errors = []
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    
    # Считаем cellXfs
    num_xfs = 0
    if "xl/styles.xml" in zf.namelist():
        try:
            styles_root = ET.fromstring(zf.read("xl/styles.xml"))
            cell_xfs = styles_root.find(f"{ns}cellXfs")
            if cell_xfs is not None:
                num_xfs = len(cell_xfs.findall(f"{ns}xf"))
        except ET.ParseError:
            pass
    
    if num_xfs == 0:
        return errors
    
    # Проверяем c/@s во всех листах
    for name in zf.namelist():
        if not (name.startswith("xl/worksheets/sheet") and name.endswith(".xml")):
            continue
        try:
            root = ET.fromstring(zf.read(name))
            for c in root.findall(f".//{ns}c"):
                s_str = c.get("s")
                if s_str:
                    try:
                        s = int(s_str)
                        if s >= num_xfs:
                            errors.append(f"{name}: стиль {s} >= числа cellXfs ({num_xfs})")
                            break  # одно нарушение на лист
                    except ValueError:
                        pass
        except ET.ParseError:
            pass
    
    return errors


def check_cols_before_sheetdata(zf: zipfile.ZipFile) -> list[str]:
    """Проверка 6: <cols> идёт до <sheetData>."""
    errors = []
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    
    for name in zf.namelist():
        if not (name.startswith("xl/worksheets/sheet") and name.endswith(".xml")):
            continue
        try:
            root = ET.fromstring(zf.read(name))
            cols_idx = -1
            sheetdata_idx = -1
            # Проходим ВСЕ дочерние элементы без break
            for i, child in enumerate(root):
                tag = child.tag.replace(ns, "")
                if tag == "cols":
                    cols_idx = i
                elif tag == "sheetData":
                    sheetdata_idx = i
            
            if cols_idx >= 0 and sheetdata_idx >= 0 and cols_idx > sheetdata_idx:
                errors.append(f"{name}: <cols> после <sheetData>")
        except ET.ParseError:
            pass
    
    return errors


def check_dimension(zf: zipfile.ZipFile) -> list[str]:
    """Проверка 7: <dimension ref> не меньше фактических данных."""
    errors = []
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    
    for name in zf.namelist():
        if not (name.startswith("xl/worksheets/sheet") and name.endswith(".xml")):
            continue
        try:
            root = ET.fromstring(zf.read(name))
            
            # Извлекаем dimension
            dim_elem = root.find(f"{ns}dimension")
            if dim_elem is None:
                continue
            
            dim_ref = dim_elem.get("ref", "")
            if not dim_ref:
                continue
            
            # Парсим dimension (A1:XFD1048576 или A1)
            dim_match = re.match(r"^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$", dim_ref)
            if not dim_match:
                continue
            
            dim_max_col = column_to_number(dim_match.group(3) or dim_match.group(1))
            dim_max_row = int(dim_match.group(4) or dim_match.group(2))
            
            # Находим фактические максимумы
            actual_max_col = 0
            actual_max_row = 0
            for c in root.findall(f".//{ns}c"):
                ref = c.get("r", "")
                if not ref:
                    continue
                col = column_from_cell_ref(ref)
                if col:
                    col_num = column_to_number(col)
                    actual_max_col = max(actual_max_col, col_num)
                
                row_match = re.search(r"(\d+)$", ref)
                if row_match:
                    row_num = int(row_match.group(1))
                    actual_max_row = max(actual_max_row, row_num)
            
            if actual_max_col > dim_max_col or actual_max_row > dim_max_row:
                errors.append(f"{name}: dimension {dim_ref} меньше фактических данных")
        
        except ET.ParseError:
            pass
    
    return errors


def check_data_validations(zf: zipfile.ZipFile) -> tuple[list[str], list[str]]:
    """Проверка 8: проверки данных.
    
    Возвращает (errors, warnings).
    """
    errors = []
    warnings = []
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    
    for name in zf.namelist():
        if not (name.startswith("xl/worksheets/sheet") and name.endswith(".xml")):
            continue
        try:
            root = ET.fromstring(zf.read(name))
            
            for dv in root.findall(f".//{ns}dataValidation"):
                formula1_elem = dv.find(f"{ns}formula1")
                if formula1_elem is None or not formula1_elem.text:
                    continue
                
                formula1 = formula1_elem.text.strip()
                sqref = dv.get("sqref", "")
                
                # Встроенный список (formula1 в кавычках)
                if formula1.startswith('"') and formula1.endswith('"'):
                    content = formula1[1:-1]
                    if len(content) > 255:
                        errors.append(f"{name}: inline-список проверки данных {len(content)} симв. > 255")
                
                # sqref или formula1 на другой лист
                sheet_ref_pattern = r"(?:'[^']*'|[A-Za-z0-9_]+)!"
                if re.search(sheet_ref_pattern, sqref):
                    errors.append(f"{name}: sqref ссылается на другой лист")
                if re.search(sheet_ref_pattern, formula1):
                    errors.append(f"{name}: formula1 ссылается на другой лист")
                
                # sqref > 40 адресов
                if sqref:
                    addresses = sqref.split()
                    if len(addresses) > 40:
                        warnings.append(f"{name}: sqref содержит {len(addresses)} адресов (> 40)")
        
        except ET.ParseError:
            pass
    
    return errors, warnings


def check_book(filepath: Path) -> tuple[list[str], list[str]]:
    """Проверяет книгу. Возвращает (errors, warnings)."""
    all_errors = []
    all_warnings = []
    
    # 1. Архив
    all_errors.extend(check_archive_integrity(filepath))
    if any("не является zip" in e or "повреждён" in e for e in all_errors):
        return all_errors, all_warnings
    
    try:
        with zipfile.ZipFile(filepath) as zf:
            # 2. XML
            all_errors.extend(check_xml_parsable(zf))
            
            # 3. Порядок строк
            all_errors.extend(check_row_order(zf))
            
            # 4. Порядок ячеек
            all_errors.extend(check_cell_order(zf))
            
            # 5. Стили
            all_errors.extend(check_styles(zf))
            
            # 6. Колонки
            all_errors.extend(check_cols_before_sheetdata(zf))
            
            # 7. Габарит
            all_errors.extend(check_dimension(zf))
            
            # 8. Проверки данных
            dv_errors, dv_warnings = check_data_validations(zf)
            all_errors.extend(dv_errors)
            all_warnings.extend(dv_warnings)
    
    except Exception as e:
        all_errors.append(f"ошибка чтения: {e}")
    
    return all_errors, all_warnings


def main() -> int:
    if len(sys.argv) < 2:
        print("Использование: python em4_build/check_book.py <книга.xlsm> [ещё книги...]", file=sys.stderr)
        return 2
    
    any_errors = False
    
    for filepath_str in sys.argv[1:]:
        filepath = Path(filepath_str)
        if not filepath.exists():
            print(f"{filepath.name}: ОШИБКА | файл не найден")
            any_errors = True
            continue
        
        errors, warnings = check_book(filepath)
        
        if errors:
            any_errors = True
            print(f"{filepath.name}: ОШИБКА | нарушений {len(errors)}")
            for err in errors:
                print(f"  {err}")
        else:
            print(f"{filepath.name}: OK | нарушений 0")
        
        for warn in warnings:
            print(f"  [предупреждение] {warn}")
    
    return 1 if any_errors else 0


if __name__ == "__main__":
    sys.exit(main())
