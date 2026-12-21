# -*- coding: utf-8 -*-
"""
قارئ عام لملفات Excel (.xlsx) باستخدام مكتبة Python القياسية فقط.
لا يعتمد على اسم ورقة ثابت أو رقم صف عناوين ثابت.
"""

from __future__ import annotations

import io
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from typing import Dict, List, Optional, Tuple, Union

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL_OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"

COL_REF_RE = re.compile(r"^([A-Za-z]+)\d+$")


class XlsxReadError(Exception):
    """خطأ واضح بالعربية عند تعذر قراءة ملف Excel."""


def col_letters_to_index(col_letters: str) -> int:
    idx = 0
    for ch in col_letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def index_to_col_letters(idx: int) -> str:
    res = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(ord("A") + rem) + res
    return res


def _resolve_sheet_target(target: str) -> str:
    target = target.replace("\\", "/")
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join("xl", target))


def _read_shared_strings(zf: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    raw = zf.read("xl/sharedStrings.xml")
    root = ET.fromstring(raw)
    shared: List[str] = []
    for si in root.findall(f"{{{NS_MAIN}}}si"):
        direct_t = si.find(f"{{{NS_MAIN}}}t")
        if direct_t is not None and not si.findall(f"{{{NS_MAIN}}}r"):
            shared.append(direct_t.text or "")
        else:
            parts: List[str] = []
            for r in si.findall(f"{{{NS_MAIN}}}r"):
                t_el = r.find(f"{{{NS_MAIN}}}t")
                if t_el is not None and t_el.text:
                    parts.append(t_el.text)
            if not parts and direct_t is not None and direct_t.text:
                parts.append(direct_t.text)
            shared.append("".join(parts))
    return shared


def _extract_inline_str(cell: ET.Element) -> str:
    is_el = cell.find(f"{{{NS_MAIN}}}is")
    if is_el is None:
        return ""
    parts: List[str] = []
    t_direct = is_el.find(f"{{{NS_MAIN}}}t")
    if t_direct is not None and t_direct.text:
        parts.append(t_direct.text)
    for r in is_el.findall(f"{{{NS_MAIN}}}r"):
        t_el = r.find(f"{{{NS_MAIN}}}t")
        if t_el is not None and t_el.text:
            parts.append(t_el.text)
    return "".join(parts)


def _list_sheets(zf: zipfile.ZipFile) -> List[Tuple[str, str]]:
    if "xl/workbook.xml" not in zf.namelist():
        raise XlsxReadError("الملف المرفوع ليس ملف Excel (.xlsx) صالحاً: بنية workbook.xml مفقودة.")
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))

    rels_map: Dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in zf.namelist():
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rels_root.findall(f"{{{NS_REL_PKG}}}Relationship"):
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target")
            if rid and target:
                rels_map[rid] = _resolve_sheet_target(target)

    sheets: List[Tuple[str, str]] = []
    sheets_el = wb_root.find(f"{{{NS_MAIN}}}sheets")
    if sheets_el is None:
        return sheets
    for sh in sheets_el.findall(f"{{{NS_MAIN}}}sheet"):
        name = sh.attrib.get("name", "")
        rid = sh.attrib.get(f"{{{NS_REL_OFFICE}}}id", "")
        target = rels_map.get(rid, "")
        if name and target:
            sheets.append((name, target))
    return sheets


def _open_zip(source: Union[bytes, io.BytesIO, str]) -> zipfile.ZipFile:
    try:
        if isinstance(source, bytes):
            return zipfile.ZipFile(io.BytesIO(source), "r")
        return zipfile.ZipFile(source, "r")
    except zipfile.BadZipFile as exc:
        raise XlsxReadError("تعذر فتح الملف. تأكد أن الملف بصيغة Excel الحديثة (.xlsx) وغير تالف.") from exc
    except FileNotFoundError as exc:
        raise XlsxReadError("لم يتم العثور على الملف المطلوب.") from exc


def list_xlsx_sheets(source: Union[bytes, io.BytesIO, str]) -> List[Dict[str, object]]:
    """قراءة قائمة الأوراق مع عدد الصفوف التقريبي لكل ورقة لاقتراح ورقة البيانات."""
    with _open_zip(source) as zf:
        sheets = _list_sheets(zf)
        out: List[Dict[str, object]] = []
        for name, target_path in sheets:
            row_count = 0
            if target_path in zf.namelist():
                ws_root = ET.fromstring(zf.read(target_path))
                sheet_data = ws_root.find(f"{{{NS_MAIN}}}sheetData")
                if sheet_data is not None:
                    row_count = len(sheet_data.findall(f"{{{NS_MAIN}}}row"))
            out.append({"name": name, "row_count": row_count})
        return out


def read_xlsx_sheet(
    source: Union[bytes, io.BytesIO, str],
    sheet_name: Optional[str] = None,
) -> Tuple[Dict[int, Dict[int, str]], List[str], str]:
    """
    قراءة ورقة محددة (أو أول ورقة متاحة) من ملف .xlsx.
    يعيد: (قاموس {رقم_الصف_1_based: {رقم_العمود_0_based: النص}}, أسماء الأوراق, اسم الورقة المقروءة).
    """
    with _open_zip(source) as zf:
        sheets = _list_sheets(zf)
        if not sheets:
            raise XlsxReadError("الملف لا يحتوي على أي أوراق بيانات.")
        available_names = [name for name, _ in sheets]

        target_name = ""
        target_path = None
        if sheet_name:
            for name, path in sheets:
                if name.strip() == sheet_name.strip():
                    target_name = name
                    target_path = path
                    break
            if not target_path:
                shown = "، ".join(f"«{n}»" for n in available_names)
                raise XlsxReadError(
                    f"الورقة المطلوبة «{sheet_name}» غير موجودة في الملف. الأوراق الموجودة: {shown}."
                )
        else:
            target_name, target_path = sheets[0]

        if target_path not in zf.namelist():
            raise XlsxReadError(f"ملف بيانات الورقة «{target_name}» غير موجود داخل حزمة Excel.")

        shared_strings = _read_shared_strings(zf)
        ws_root = ET.fromstring(zf.read(target_path))
        sheet_data = ws_root.find(f"{{{NS_MAIN}}}sheetData")
        rows: Dict[int, Dict[int, str]] = {}
        if sheet_data is None:
            return rows, available_names, target_name

        for row_el in sheet_data.findall(f"{{{NS_MAIN}}}row"):
            row_attr = row_el.attrib.get("r")
            if not row_attr or not row_attr.isdigit():
                row_num = max(rows.keys(), default=0) + 1
            else:
                row_num = int(row_attr)

            row_map: Dict[int, str] = {}
            next_col_idx = 0
            for cell in row_el.findall(f"{{{NS_MAIN}}}c"):
                ref = cell.attrib.get("r", "")
                m = COL_REF_RE.match(ref)
                if m:
                    col_idx = col_letters_to_index(m.group(1))
                else:
                    col_idx = next_col_idx
                next_col_idx = col_idx + 1

                cell_type = cell.attrib.get("t", "")
                v_el = cell.find(f"{{{NS_MAIN}}}v")
                raw_v = v_el.text if v_el is not None and v_el.text is not None else ""

                if cell_type == "s":
                    if raw_v.isdigit():
                        idx = int(raw_v)
                        value = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                    else:
                        value = ""
                elif cell_type == "inlineStr":
                    value = _extract_inline_str(cell)
                elif cell_type == "b":
                    value = "TRUE" if raw_v == "1" else "FALSE"
                elif cell_type == "str":
                    value = raw_v
                else:
                    value = raw_v

                row_map[col_idx] = value

            rows[row_num] = row_map

        return rows, available_names, target_name
