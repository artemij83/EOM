#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""guard_prefixes.py — проверка целостности xlsx/xlsm файлов.

Проверки (FAIL):
  1. Все части .xml и .rels разбираются
  2. Префиксы из mc:Ignorable объявлены в области видимости
  3. r:id листов разрешаются в соответствующие .rels
  4. xr:uid листов уникальны (дубли — FAIL)
  5. Порядок дочерних элементов worksheet (CT_Worksheet)
  6. sharedStrings: count и uniqueCount
  7. Определённые имена (definedName): дубли, длина, адрес-подобие, #REF!, лист
  8. Листы: имя (длина, символы, дубли), sheetId (дубли)

Проверки (WARN — не влияют на код возврата):
  - xr:uid пустой или нулевой {00000000-...}

Запуск: python guard_prefixes.py <файл.xlsx|.xlsm> [<файл> ...]
Возврат: 0 — нет FAIL (могут быть WARN), 1 — есть FAIL
"""
from __future__ import annotations

import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

# Namespace URIs
NS_SPREADSHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

# Ожидаемый порядок дочерних элементов worksheet (CT_Worksheet)
WORKSHEET_ORDER = [
    "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
    "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter",
    "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
    "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
    "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
    "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
    "legacyDrawing", "legacyDrawingHF", "picture", "oleObjects", "controls",
    "webPublishItems", "tableParts", "extLst",
]
WORKSHEET_ORDER_MAP = {name: i for i, name in enumerate(WORKSHEET_ORDER)}

# Запрещённые символы в имени листа
SHEET_NAME_FORBIDDEN = set("[]:*?/\\")

# Паттерн: имя похоже на адрес ячейки (A1, XFD1048576, AA100 и т.п.)
CELL_ADDRESS_RE = re.compile(r"^[A-Z]{1,3}\d{1,7}$")


# ──────────────────────────────────────────────────────────────
# Утилиты
# ──────────────────────────────────────────────────────────────

def localname(tag: str) -> str:
    """{namespace}localname -> localname"""
    if tag.startswith("{"):
        return tag.split("}", 1)[1]
    return tag


def check_xml_parsable(data: bytes) -> str | None:
    try:
        ET.fromstring(data)
        return None
    except ET.ParseError as e:
        return str(e)


def extract_declared_prefixes(xml_text: str) -> set[str]:
    prefixes: set[str] = set()
    for m in re.finditer(r"xmlns:([a-zA-Z_][\w.-]*)=", xml_text):
        prefixes.add(m.group(1))
    return prefixes


def extract_ignorable_prefixes(xml_text: str) -> set[str]:
    m = re.search(r"(?:mc:)?Ignorable=\"([^\"]+)\"", xml_text)
    return set(m.group(1).split()) if m else set()


# ──────────────────────────────────────────────────────────────
# Проверка 2: mc:Ignorable
# ──────────────────────────────────────────────────────────────

def check_ignorable_in_part(zf: zipfile.ZipFile, part: str) -> list[str]:
    errors: list[str] = []
    try:
        xml_text = zf.read(part).decode("utf-8")
        ignorable = extract_ignorable_prefixes(xml_text)
        if ignorable:
            declared = extract_declared_prefixes(xml_text)
            missing = ignorable - declared
            if missing:
                errors.append(
                    f"undeclared prefixes in mc:Ignorable: {', '.join(sorted(missing))}"
                )
    except Exception as e:
        errors.append(f"error reading: {e}")
    return errors


# ──────────────────────────────────────────────────────────────
# Проверка 3: r:id в workbook
# ──────────────────────────────────────────────────────────────

def check_workbook_rids(zf: zipfile.ZipFile) -> list[str]:
    errors: list[str] = []
    try:
        wb_text = zf.read("xl/workbook.xml").decode("utf-8")
        for m in re.finditer(r'<sheet\b[^>]*\br:id="([^"]+)"', wb_text):
            rid = m.group(1)
            rels_path = "xl/_rels/workbook.xml.rels"
            if rels_path not in zf.namelist():
                errors.append(f"missing workbook.xml.rels for r:id={rid}")
            else:
                rels_text = zf.read(rels_path).decode("utf-8")
                if f'Id="{rid}"' not in rels_text:
                    errors.append(f"r:id={rid} not found in workbook.xml.rels")
                else:
                    tm = re.search(rf'Id="{rid}"[^>]*Target="([^"]+)"', rels_text)
                    if tm:
                        target = tm.group(1)
                        full = f"xl/{target}" if not target.startswith("/") else target.lstrip("/")
                        if full not in zf.namelist():
                            errors.append(f"target {full} for r:id={rid} not found")
    except KeyError:
        errors.append("xl/workbook.xml not found")
    except Exception as e:
        errors.append(f"error: {e}")
    return errors


# ──────────────────────────────────────────────────────────────
# Проверка 4: xr:uid (дубли — FAIL, пустые/нулевые — WARN)
# ──────────────────────────────────────────────────────────────

def check_xr_uids(zf: zipfile.ZipFile) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []
    uids: dict[str, str] = {}

    for name in zf.namelist():
        if not re.match(r"xl/worksheets/sheet\d+\.xml$", name):
            continue
        try:
            xml_text = zf.read(name).decode("utf-8")
            um = re.search(r'xr:uid="([^"]*)"', xml_text)
            if not um:
                warnings.append(f"{name}: missing xr:uid")
                continue
            uid = um.group(1)
            if not uid.strip() or uid == "{00000000-0000-0000-0000-000000000000}":
                warnings.append(f"{name}: empty or zero xr:uid")
            else:
                if uid in uids:
                    errors.append(
                        f"{name}: duplicate xr:uid={uid} (also in {uids[uid]})"
                    )
                else:
                    uids[uid] = name
        except Exception as e:
            errors.append(f"{name}: error reading: {e}")

    return errors, warnings


# ──────────────────────────────────────────────────────────────
# Проверка 5: порядок элементов worksheet
# ──────────────────────────────────────────────────────────────

def check_worksheet_order(zf: zipfile.ZipFile) -> tuple[list[str], list[str]]:
    """mc:AlternateContent на месте controls — допустим, игнорируется."""
    errors: list[str] = []
    warnings: list[str] = []

    for name in zf.namelist():
        if not re.match(r"xl/worksheets/sheet\d+\.xml$", name):
            continue
        try:
            root = ET.fromstring(zf.read(name))
        except ET.ParseError:
            continue  # уже отмечено в check_xml_parsable
        except Exception as e:
            errors.append(f"{name}: error checking order: {e}")
            continue

        child_names: list[str] = []
        for child in root:
            # mc:AlternateContent допустим — пропускаем
            if child.tag == f"{{{NS_MC}}}AlternateContent":
                continue
            child_names.append(localname(child.tag))

        prev_idx = -1
        prev_name: str | None = None
        for ln in child_names:
            if ln in WORKSHEET_ORDER_MAP:
                idx = WORKSHEET_ORDER_MAP[ln]
                if idx < prev_idx:
                    errors.append(
                        f"{name}: element '{ln}' is out of order (after '{prev_name}')"
                    )
                prev_idx = idx
                prev_name = ln
            else:
                warnings.append(f"{name}: unknown child element '{ln}'")

    return errors, warnings


# ──────────────────────────────────────────────────────────────
# Проверка 6: sharedStrings count / uniqueCount
# ──────────────────────────────────────────────────────────────

def check_shared_strings(zf: zipfile.ZipFile) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []
    ss_path = "xl/sharedStrings.xml"
    if ss_path not in zf.namelist():
        return errors, warnings

    try:
        ss_root = ET.fromstring(zf.read(ss_path))
        declared_count = ss_root.get("count")
        declared_unique = ss_root.get("uniqueCount")

        actual_si = sum(1 for c in ss_root if localname(c.tag) == "si")

        # Считаем ячейки t="s" во всех листах
        actual_refs = 0
        for name in zf.namelist():
            if re.match(r"xl/worksheets/sheet\d+\.xml$", name):
                try:
                    text = zf.read(name).decode("utf-8")
                    actual_refs += len(re.findall(r'<c\b[^>]*\bt="s"', text))
                except Exception:
                    pass

        if declared_count is not None:
            try:
                if int(declared_count) != actual_refs:
                    errors.append(
                        f'{ss_path}: count={declared_count} but actual t="s" cells={actual_refs}'
                    )
            except ValueError:
                errors.append(f"{ss_path}: invalid count attribute: {declared_count}")

        if declared_unique is not None:
            try:
                if int(declared_unique) != actual_si:
                    errors.append(
                        f"{ss_path}: uniqueCount={declared_unique} but actual si elements={actual_si}"
                    )
            except ValueError:
                errors.append(f"{ss_path}: invalid uniqueCount attribute: {declared_unique}")

    except ET.ParseError:
        pass
    except Exception as e:
        errors.append(f"{ss_path}: error: {e}")

    return errors, warnings


# ──────────────────────────────────────────────────────────────
# Вспомогательные: извлечение имён листов
# ──────────────────────────────────────────────────────────────

def get_sheet_names(zf: zipfile.ZipFile) -> list[str]:
    names: list[str] = []
    try:
        root = ET.fromstring(zf.read("xl/workbook.xml"))
        for child in root:
            if localname(child.tag) == "sheets":
                for s in child:
                    if localname(s.tag) == "sheet":
                        names.append(s.get("name", ""))
    except Exception:
        pass
    return names


# ──────────────────────────────────────────────────────────────
# Проверка 7: определённые имена (definedName)
# ──────────────────────────────────────────────────────────────

def check_defined_names(
    zf: zipfile.ZipFile, sheet_names: list[str]
) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []
    sheet_names_lower = {s.lower() for s in sheet_names}

    try:
        root = ET.fromstring(zf.read("xl/workbook.xml"))
        defined: list[tuple[str, str]] = []
        for child in root:
            if localname(child.tag) == "definedName":
                defined.append((child.get("name", ""), (child.text or "").strip()))

        seen: dict[str, str] = {}
        for name, formula in defined:
            key = name.lower()

            # дубли
            if key in seen:
                errors.append(
                    f"xl/workbook.xml: duplicate definedName '{name}' (also as '{seen[key]}')"
                )
            else:
                seen[key] = name

            # длина
            if len(name) > 255:
                errors.append(
                    f"xl/workbook.xml: definedName '{name[:30]}...' too long ({len(name)} > 255)"
                )

            # похоже на адрес ячейки
            if CELL_ADDRESS_RE.match(name):
                errors.append(
                    f"xl/workbook.xml: definedName '{name}' looks like a cell address"
                )

            # #REF!
            if "#REF!" in formula:
                errors.append(
                    f"xl/workbook.xml: definedName '{name}' contains #REF!"
                )

            # ссылка на несуществующий лист
            for ref in re.findall(r"'?([^'!]+)'?!", formula):
                ref_clean = ref.strip().strip("'")
                if not ref_clean or ref_clean.startswith("#"):
                    continue
                if "[" in ref_clean:
                    continue  # внешняя ссылка
                if ref_clean.lower() not in sheet_names_lower:
                    errors.append(
                        f"xl/workbook.xml: definedName '{name}' references "
                        f"non-existent sheet '{ref_clean}'"
                    )

    except KeyError:
        pass
    except ET.ParseError:
        pass
    except Exception as e:
        errors.append(f"xl/workbook.xml: definedName error: {e}")

    return errors, warnings


# ──────────────────────────────────────────────────────────────
# Проверка 8: листы (имя, sheetId)
# ──────────────────────────────────────────────────────────────

def check_sheets(zf: zipfile.ZipFile) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []

    try:
        root = ET.fromstring(zf.read("xl/workbook.xml"))
        seen_names: dict[str, str] = {}
        seen_ids: dict[str, str] = {}

        for child in root:
            if localname(child.tag) != "sheets":
                continue
            for sheet in child:
                if localname(sheet.tag) != "sheet":
                    continue
                name = sheet.get("name", "")
                sid = sheet.get("sheetId", "")

                # длина имени
                if len(name) > 31:
                    errors.append(
                        f"xl/workbook.xml: sheet name '{name[:20]}...' "
                        f"too long ({len(name)} > 31)"
                    )

                # запрещённые символы
                bad = set(name) & SHEET_NAME_FORBIDDEN
                if bad:
                    errors.append(
                        f"xl/workbook.xml: sheet name '{name}' contains "
                        f"forbidden characters: {''.join(sorted(bad))}"
                    )

                # дубли имён
                key = name.lower()
                if key in seen_names:
                    errors.append(
                        f"xl/workbook.xml: duplicate sheet name '{name}' "
                        f"(also as '{seen_names[key]}')"
                    )
                else:
                    seen_names[key] = name

                # дубли sheetId
                if sid:
                    if sid in seen_ids:
                        errors.append(
                            f"xl/workbook.xml: duplicate sheetId={sid} "
                            f"(also for sheet '{seen_ids[sid]}')"
                        )
                    else:
                        seen_ids[sid] = name

    except KeyError:
        pass
    except ET.ParseError:
        pass
    except Exception as e:
        errors.append(f"xl/workbook.xml: sheet error: {e}")

    return errors, warnings


# ──────────────────────────────────────────────────────────────
# Главная проверка файла
# ──────────────────────────────────────────────────────────────

def check_file(filepath: Path) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []

    try:
        with zipfile.ZipFile(filepath) as zf:
            # 1 + 2: XML parsable + mc:Ignorable
            for name in zf.namelist():
                if name.endswith(".xml") or name.endswith(".rels"):
                    data = zf.read(name)
                    err = check_xml_parsable(data)
                    if err:
                        errors.append(f"{name}: XML parse error: {err}")
                    elif name.endswith(".xml"):
                        for e in check_ignorable_in_part(zf, name):
                            errors.append(f"{name}: {e}")

            # 3: r:id
            for e in check_workbook_rids(zf):
                errors.append(f"xl/workbook.xml: {e}")

            # 4: xr:uid
            uid_err, uid_warn = check_xr_uids(zf)
            errors.extend(uid_err)
            warnings.extend(uid_warn)

            # 5: порядок worksheet
            ord_err, ord_warn = check_worksheet_order(zf)
            errors.extend(ord_err)
            warnings.extend(ord_warn)

            # 6: sharedStrings
            ss_err, ss_warn = check_shared_strings(zf)
            errors.extend(ss_err)
            warnings.extend(ss_warn)

            # 8: листы (нужны имена для definedName)
            sheet_names = get_sheet_names(zf)
            sh_err, sh_warn = check_sheets(zf)
            errors.extend(sh_err)
            warnings.extend(sh_warn)

            # 7: определённые имена
            dn_err, dn_warn = check_defined_names(zf, sheet_names)
            errors.extend(dn_err)
            warnings.extend(dn_warn)

    except zipfile.BadZipFile as e:
        errors.append(f"not a valid zip file: {e}")
    except Exception as e:
        errors.append(f"unexpected error: {e}")

    return errors, warnings


# ──────────────────────────────────────────────────────────────
# CLI
# ──────────────────────────────────────────────────────────────

def main() -> int:
    if len(sys.argv) < 2:
        print(
            "Usage: python guard_prefixes.py <file.xlsx|.xlsm> [<file> ...]",
            file=sys.stderr,
        )
        return 2

    any_fail = False

    for filepath_str in sys.argv[1:]:
        filepath = Path(filepath_str)
        if not filepath.exists():
            print(f"FAIL  {filepath}: file not found")
            print(f"ИТОГО {filepath.name}: FAIL, нарушений 1, предупреждений 0")
            any_fail = True
            continue

        errors, warnings = check_file(filepath)

        for err in errors:
            print(f"FAIL  {filepath.name}: {err}")
        for warn in warnings:
            print(f"WARN  {filepath.name}: {warn}")

        if errors:
            any_fail = True
            print(
                f"ИТОГО {filepath.name}: FAIL, "
                f"нарушений {len(errors)}, предупреждений {len(warnings)}"
            )
        else:
            print(
                f"ИТОГО {filepath.name}: OK, "
                f"нарушений 0, предупреждений {len(warnings)}"
            )

    return 1 if any_fail else 0


if __name__ == "__main__":
    sys.exit(main())
