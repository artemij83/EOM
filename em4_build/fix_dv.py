#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""fix_dv.py — починка книги Excel с длинными inline-списками проверок данных.

Проблема: встроенный список проверки данных > 255 символов вызывает
"Ошибка в части содержимого" в Excel.

Решение: вынести значения в скрытую колонку, правило ссылается на диапазон.

Запуск: python em4_build/fix_dv.py <вход.xlsm> <выход.xlsm>
"""
from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path

# Импортируем check_book для проверки результата
sys.path.insert(0, str(Path(__file__).parent))
from check_book import check_book


def column_to_letter(num: int) -> str:
    """Число в колонку (1=A, 26=Z, 27=AA)."""
    result = ""
    while num > 0:
        num, remainder = divmod(num - 1, 26)
        result = chr(65 + remainder) + result
    return result


def column_from_cell_ref(ref: str) -> str:
    """Извлекает колонку из ссылки (A1 -> A)."""
    m = re.match(r"^([A-Z]+)", ref)
    return m.group(1) if m else ""


def column_to_number(col: str) -> int:
    """Колонка в число (A=1, Z=26, AA=27)."""
    num = 0
    for c in col:
        num = num * 26 + (ord(c) - ord('A') + 1)
    return num


def compress_sqref(sqref: str) -> str:
    """Сжимает sqref: последовательные адреса одного столбца → диапазон.
    
    Пример: AX8 AX9 AX10 AX11 -> AX8:AX11
    """
    if not sqref:
        return sqref
    
    addresses = sqref.split()
    if len(addresses) <= 1:
        return sqref
    
    # Группируем по колонке
    groups: dict[str, list[int]] = {}
    for addr in addresses:
        m = re.match(r"^([A-Z]+)(\d+)$", addr)
        if not m:
            return sqref  # не можем сжать
        col = m.group(1)
        row = int(m.group(2))
        if col not in groups:
            groups[col] = []
        groups[col].append(row)
    
    # Сжимаем последовательные номера строк
    result_parts = []
    for col in sorted(groups.keys(), key=column_to_number):
        rows = sorted(groups[col])
        i = 0
        while i < len(rows):
            start = rows[i]
            end = start
            while i + 1 < len(rows) and rows[i + 1] == rows[i] + 1:
                i += 1
                end = rows[i]
            
            if start == end:
                result_parts.append(f"{col}{start}")
            else:
                result_parts.append(f"{col}{start}:{col}{end}")
            i += 1
    
    return " ".join(result_parts)


def find_free_column_right_of_dimension(sheet_xml: str) -> str:
    """Находит первую свободную колонку правее dimension."""
    dim_match = re.search(r'<dimension\s+ref="([A-Z]+)\d+(?::([A-Z]+)\d+)?"', sheet_xml)
    if dim_match:
        max_col = dim_match.group(2) or dim_match.group(1)
        max_col_num = column_to_number(max_col)
        return column_to_letter(max_col_num + 1)
    return "A"  # fallback


def fix_data_validation(sheet_xml: str, dv_match: re.Match) -> tuple[str, str, int]:
    """Чинит одно правило проверки данных.
    
    Возвращает (новый sheet_xml, колонка, количество значений).
    """
    formula1_match = re.search(r"<formula1>(.*?)</formula1>", dv_match.group(0))
    if not formula1_match:
        return sheet_xml, "", 0
    
    formula1 = formula1_match.group(1).strip()
    if not (formula1.startswith('"') and formula1.endswith('"')):
        return sheet_xml, "", 0
    
    content = formula1[1:-1]
    if len(content) <= 255:
        return sheet_xml, "", 0
    
    # Разбираем список
    values = [v.strip() for v in content.split(",") if v.strip()]
    if not values:
        return sheet_xml, "", 0
    
    # Находим свободную колонку
    target_col = find_free_column_right_of_dimension(sheet_xml)
    target_col_num = column_to_number(target_col)
    
    # Ищем <sheetData>
    sheetdata_match = re.search(r"(<sheetData[^>]*>)(.*?)(</sheetData>)", sheet_xml, re.DOTALL)
    if not sheetdata_match:
        return sheet_xml, "", 0
    
    sheetdata_content = sheetdata_match.group(2)
    
    # Извлекаем все существующие строки с их номерами
    row_pattern = re.compile(r'(<row\s+r="(\d+)"[^>]*>)(.*?)(</row>)', re.DOTALL)
    existing_rows: dict[int, tuple[str, str, str, str]] = {}  # row_num -> (open_tag, row_num_str, content, close_tag)
    
    for m in row_pattern.finditer(sheetdata_content):
        row_num = int(m.group(2))
        existing_rows[row_num] = (m.group(1), m.group(2), m.group(3), m.group(4))
    
    # Для каждого значения создаём/обновляем свою строку
    for i, value in enumerate(values):
        row_num = i + 2  # значения начинаются со строки 2
        value_escaped = value.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        cell_xml = f'<c r="{target_col}{row_num}" t="inlineStr"><is><t>{value_escaped}</t></is></c>'
        
        if row_num in existing_rows:
            # Добавляем ячейку в существующую строку
            open_tag, row_num_str, content, close_tag = existing_rows[row_num]
            
            # Обновляем spans
            spans_match = re.search(r'spans="(\d+:\d+)"', open_tag)
            if spans_match:
                old_spans = spans_match.group(1)
                min_col_str, max_col_str = old_spans.split(":")
                new_max_col = max(int(max_col_str), target_col_num)
                new_spans = f"{min_col_str}:{new_max_col}"
                open_tag = open_tag.replace(f'spans="{old_spans}"', f'spans="{new_spans}"')
            else:
                # Добавляем spans атрибут
                open_tag = open_tag.replace(f'r="{row_num}"', f'r="{row_num}" spans="1:{target_col_num}"')
            
            # Вставляем ячейку перед </row>
            new_content = content + cell_xml
            existing_rows[row_num] = (open_tag, row_num_str, new_content, close_tag)
        else:
            # Создаём новую строку
            new_row = f'<row r="{row_num}" spans="1:{target_col_num}">{cell_xml}</row>'
            existing_rows[row_num] = (new_row, str(row_num), "", "")
    
    # Пересобираем sheetData в правильном порядке строк
    new_sheetdata_parts = []
    for row_num in sorted(existing_rows.keys()):
        open_tag, row_num_str, content, close_tag = existing_rows[row_num]
        if content or close_tag:
            # Существующая строка с обновлённым содержимым
            new_sheetdata_parts.append(f"{open_tag}{content}{close_tag}")
        else:
            # Новая строка (уже полностью сформирована в open_tag)
            new_sheetdata_parts.append(open_tag)
    
    new_sheetdata_content = "".join(new_sheetdata_parts)
    
    # Обновляем sheetData
    new_sheet_xml = sheet_xml[:sheetdata_match.start(2)] + new_sheetdata_content + sheet_xml[sheetdata_match.end(2):]
    
    # Добавляем <cols> если нет
    if "<cols>" not in new_sheet_xml:
        cols_xml = f'<cols><col min="{target_col_num}" max="{target_col_num}" width="9" customWidth="1" hidden="1"/></cols>'
        
        # Ищем место для вставки в правильном порядке (cols идёт после sheetFormatPr):
        # 1) <sheetFormatPr .../> (самозакрывающийся)
        sfp_self_closing = re.search(r"<sheetFormatPr\b[^>]*/>", new_sheet_xml)
        # 2) <sheetFormatPr ...>...</sheetFormatPr> (парный)
        sfp_paired = re.search(r"<sheetFormatPr\b[^>]*>.*?</sheetFormatPr>", new_sheet_xml, re.DOTALL)
        # 3) <dimension .../> (самозакрывающийся)
        dim_self_closing = re.search(r"<dimension\b[^>]*/>", new_sheet_xml)
        # 4) <dimension ...>...</dimension> (парный)
        dim_paired = re.search(r"<dimension\b[^>]*>.*?</dimension>", new_sheet_xml, re.DOTALL)
        # 5) открывающий тег <worksheet ...> (fallback)
        worksheet_open = re.search(r"<worksheet\b[^>]*>", new_sheet_xml)
        
        insert_pos = -1
        if sfp_self_closing:
            insert_pos = sfp_self_closing.end()
        elif sfp_paired:
            insert_pos = sfp_paired.end()
        elif dim_self_closing:
            insert_pos = dim_self_closing.end()
        elif dim_paired:
            insert_pos = dim_paired.end()
        elif worksheet_open:
            insert_pos = worksheet_open.end()
        
        if insert_pos >= 0:
            new_sheet_xml = new_sheet_xml[:insert_pos] + cols_xml + new_sheet_xml[insert_pos:]
    
    # Обновляем formula1
    new_formula1 = f"${target_col}$2:${target_col}${len(values) + 1}"
    old_dv = dv_match.group(0)
    new_dv = old_dv.replace(formula1_match.group(0), f"<formula1>{new_formula1}</formula1>")
    
    # Сжимаем sqref
    sqref_match = re.search(r'sqref="([^"]+)"', old_dv)
    if sqref_match:
        old_sqref = sqref_match.group(1)
        new_sqref = compress_sqref(old_sqref)
        if new_sqref != old_sqref:
            new_dv = new_dv.replace(f'sqref="{old_sqref}"', f'sqref="{new_sqref}"')
    
    new_sheet_xml = new_sheet_xml.replace(old_dv, new_dv)
    
    # Обновляем dimension
    dim_match = re.search(r'<dimension\s+ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"', new_sheet_xml)
    if dim_match:
        old_dim = dim_match.group(0)
        max_col = dim_match.group(3) or dim_match.group(1)
        max_row = dim_match.group(4) or dim_match.group(2)
        max_col_num = column_to_number(max_col)
        max_row_num = int(max_row)
        
        new_max_col_num = max(max_col_num, target_col_num)
        new_max_row_num = max(max_row_num, len(values) + 1)
        
        new_max_col = column_to_letter(new_max_col_num)
        new_dim = f'<dimension ref="{dim_match.group(1)}{dim_match.group(2)}:{new_max_col}{new_max_row_num}"'
        new_sheet_xml = new_sheet_xml.replace(old_dim, new_dim)
    
    return new_sheet_xml, target_col, len(values)


def fix_dv(src: Path, dst: Path) -> int:
    """Чинит книгу. Возвращает код: 0 — успех, 2 — есть нарушения после починки."""
    
    # 1. Читаем все части в словарь
    parts: dict[str, bytes] = {}
    with zipfile.ZipFile(src) as zf:
        for info in zf.infolist():
            parts[info.filename] = zf.read(info.filename)
    
    # 2. Чиним листы
    fixed_count = 0
    for name in list(parts.keys()):
        if not (name.startswith("xl/worksheets/sheet") and name.endswith(".xml")):
            continue
        
        sheet_xml = parts[name].decode("utf-8")
        
        # Ищем все dataValidation с длинными inline-списками
        dv_pattern = re.compile(r"<dataValidation\b[^>]*>.*?</dataValidation>", re.DOTALL)
        
        for dv_match in dv_pattern.finditer(sheet_xml):
            formula1_match = re.search(r"<formula1>(.*?)</formula1>", dv_match.group(0))
            if not formula1_match:
                continue
            
            formula1 = formula1_match.group(1).strip()
            if not (formula1.startswith('"') and formula1.endswith('"')):
                continue
            
            content = formula1[1:-1]
            if len(content) <= 255:
                continue
            
            # Чиним
            sheet_xml, col, count = fix_data_validation(sheet_xml, dv_match)
            if col:
                fixed_count += 1
        
        parts[name] = sheet_xml.encode("utf-8")
    
    # 3. Записываем во временный файл для проверки
    temp_path = dst.with_suffix(".temp.xlsm")
    with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in parts.items():
            zf.writestr(name, data)
    
    # 4. Проверяем результат
    errors, warnings = check_book(temp_path)
    if errors:
        temp_path.unlink()
        print(f"После починки остались нарушения:", file=sys.stderr)
        for err in errors:
            print(f"  {err}", file=sys.stderr)
        return 2
    
    # 5. Переименовываем в целевой файл
    temp_path.rename(dst)
    
    print(f"Починено правил: {fixed_count}")
    return 0


def main() -> int:
    if len(sys.argv) != 3:
        print("Использование: python em4_build/fix_dv.py <вход.xlsm> <выход.xlsm>", file=sys.stderr)
        return 2
    
    src = Path(sys.argv[1])
    dst = Path(sys.argv[2])
    
    if not src.exists():
        print(f"Файл не найден: {src}", file=sys.stderr)
        return 2
    
    return fix_dv(src, dst)


if __name__ == "__main__":
    sys.exit(main())
