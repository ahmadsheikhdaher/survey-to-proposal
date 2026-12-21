# -*- coding: utf-8 -*-
"""
مولّدات OOXML حقيقية وحديثة باستخدام مكتبة Python القياسية فقط:
- Excel (.xlsx) مع اتجاه RTL ومنع تفسير النصوص كصيغ تنفيذية.
- Word (.docx) الحديث مع دعم كامل لاتجاه RTL والجداول والخط العربي.
- PowerPoint (.pptx) بشرائح قابلة للتحرير 16:9 مع اتجاه RTL.
"""

from __future__ import annotations

import io
import zipfile
from typing import List, Sequence, Tuple
from xml.sax.saxutils import escape

FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def formula_safe_text(value: object) -> str:
    """معاملة نصوص الجداول كنصوص فقط لمنع حقن الصيغ التنفيذية."""
    text = "" if value is None else str(value)
    if text and text[0] in FORMULA_PREFIXES:
        return "'" + text
    return text


def _xml_esc(text: object) -> str:
    s = "" if text is None else str(text)
    # إزالة محارف التحكم غير الصالحة في XML 1.0
    s = "".join(ch for ch in s if ch in ("\t", "\n", "\r") or ord(ch) >= 0x20)
    return escape(s, {'"': "&quot;", "'": "&apos;"})


def _col_letter(idx: int) -> str:
    res = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(ord("A") + rem) + res
    return res


# ==================== 1. EXCEL (.xlsx) ====================

def build_xlsx_bytes(sheets: Sequence[Tuple[str, Sequence[str], Sequence[Sequence[object]]]]) -> bytes:
    """
    بناء ملف Excel (.xlsx) حقيقي متعدد الأوراق باتجاه RTL.
    كل عنصر في sheets: (اسم_الورقة, العناوين, الصفوف).
    """
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        overrides = [
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        ]
        sheet_xml_entries = []
        wb_sheets = []
        wb_rels = [
            '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        ]

        for idx, (raw_name, headers, rows) in enumerate(sheets, start=1):
            safe_name = (raw_name or f"ورقة_{idx}")[:31]
            for bad in ('\\', '/', '*', '?', ':', '[', ']'):
                safe_name = safe_name.replace(bad, " ")
            rid = f"rIdSheet{idx}"
            part_path = f"xl/worksheets/sheet{idx}.xml"
            overrides.append(
                f'<Override PartName="/{part_path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
            wb_sheets.append(
                f'<sheet name="{_xml_esc(safe_name)}" sheetId="{idx}" r:id="{rid}"/>'
            )
            wb_rels.append(
                f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>'
            )

            row_xmls: List[str] = []
            # صف العناوين (style s="1")
            h_cells = []
            for ci, h in enumerate(headers):
                ref = f"{_col_letter(ci)}1"
                txt = formula_safe_text(h)
                h_cells.append(f'<c r="{ref}" t="inlineStr" s="1"><is><t xml:space="preserve">{_xml_esc(txt)}</t></is></c>')
            row_xmls.append(f'<row r="1" ht="26" customHeight="1">{"".join(h_cells)}</row>')

            # صفوف البيانات (style s="2" نص ملتف RTL)
            for ri, row in enumerate(rows, start=2):
                cells = []
                for ci, val in enumerate(row):
                    ref = f"{_col_letter(ci)}{ri}"
                    txt = formula_safe_text(val)
                    cells.append(f'<c r="{ref}" t="inlineStr" s="2"><is><t xml:space="preserve">{_xml_esc(txt)}</t></is></c>')
                row_xmls.append(f'<row r="{ri}">{"".join(cells)}</row>')

            cols_xml = ""
            if headers:
                col_defs = []
                for ci, h in enumerate(headers, start=1):
                    w = min(max(len(str(h)) + 6, 16), 46)
                    col_defs.append(f'<col min="{ci}" max="{ci}" width="{w}" customWidth="1"/>')
                cols_xml = f"<cols>{''.join(col_defs)}</cols>"

            ws_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<sheetViews><sheetView rightToLeft="1" workbookViewId="0">'
                '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                '</sheetView></sheetViews>'
                f"{cols_xml}"
                f'<sheetData>{"".join(row_xmls)}</sheetData>'
                "</worksheet>"
            )
            sheet_xml_entries.append((part_path, ws_xml))

        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            + "".join(overrides)
            + "</Types>",
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<sheets>{"".join(wb_sheets)}</sheets>'
            "</workbook>",
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(wb_rels)
            + "</Relationships>",
        )
        zf.writestr(
            "xl/styles.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="2">'
            '<font><sz val="11"/><name val="Arial"/><color rgb="FF1C2733"/></font>'
            '<font><b/><sz val="11"/><name val="Arial"/><color rgb="FFFFFFFF"/></font>'
            '</fonts>'
            '<fills count="3">'
            '<fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FF1F5F78"/><bgColor indexed="64"/></patternFill></fill>'
            '</fills>'
            '<borders count="2">'
            '<border><left/><right/><top/><bottom/><diagonal/></border>'
            '<border>'
            '<left style="thin"><color rgb="FFCBD5E1"/></left>'
            '<right style="thin"><color rgb="FFCBD5E1"/></right>'
            '<top style="thin"><color rgb="FFCBD5E1"/></top>'
            '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>'
            '<diagonal/>'
            '</border>'
            '</borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="3">'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="right" vertical="top" wrapText="1" readingOrder="2"/></xf>'
            '</cellXfs>'
            '</styleSheet>',
        )
        for path, xml_txt in sheet_xml_entries:
            zf.writestr(path, xml_txt.encode("utf-8"))

    return buf.getvalue()


# ==================== 2. WORD (.docx) ====================

def _w_para(
    text: str,
    bold: bool = False,
    size_hp: int = 22,
    color: str = "1C2733",
    space_after: int = 120,
    space_before: int = 0,
    shading: str = "",
) -> str:
    shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{shading}"/>' if shading else ""
    b_xml = "<w:b/><w:bCs/>" if bold else ""
    lines = str(text or "").split("\n")
    runs: List[str] = []
    for i, line in enumerate(lines):
        if i > 0:
            runs.append("<w:r><w:br/></w:r>")
        runs.append(
            f'<w:r><w:rPr>'
            f'<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>'
            f'{b_xml}'
            f'<w:color w:val="{color}"/>'
            f'<w:sz w:val="{size_hp}"/><w:szCs w:val="{size_hp}"/>'
            f'<w:rtl/><w:lang w:val="ar-SA" w:bidi="ar-SA"/>'
            f'</w:rPr><w:t xml:space="preserve">{_xml_esc(line)}</w:t></w:r>'
        )
    return (
        f'<w:p><w:pPr>'
        f'<w:bidi/><w:jc w:val="right"/>'
        f'<w:spacing w:before="{space_before}" w:after="{space_after}" w:line="300" w:lineRule="auto"/>'
        f'{shd}'
        f'</w:pPr>{"".join(runs)}</w:p>'
    )


def _w_table(headers: Sequence[str], rows: Sequence[Sequence[str]]) -> str:
    def cell_xml(txt: str, is_hdr: bool = False) -> str:
        bg = "1F5F78" if is_hdr else "FFFFFF"
        fg = "FFFFFF" if is_hdr else "1C2733"
        return (
            '<w:tc><w:tcPr>'
            f'<w:shd w:val="clear" w:color="auto" w:fill="{bg}"/>'
            '<w:tcMar><w:top w:w="90" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/>'
            '<w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar>'
            '</w:tcPr>'
            + _w_para(txt, bold=is_hdr, size_hp=18, color=fg, space_after=0)
            + "</w:tc>"
        )

    tr_hdr = "<w:tr>" + "".join(cell_xml(str(h), True) for h in headers) + "</w:tr>"
    tr_rows = []
    for r in rows:
        tr_rows.append("<w:tr>" + "".join(cell_xml(str(v), False) for v in r) + "</w:tr>")

    return (
        '<w:tbl><w:tblPr>'
        '<w:bidiVisual/>'
        '<w:tblW w:w="5000" w:type="pct"/>'
        '<w:tblBorders>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '</w:tblBorders>'
        '</w:tblPr>'
        + tr_hdr
        + "".join(tr_rows)
        + "</w:tbl>"
    )


def build_docx_bytes(
    title: str,
    subtitle: str,
    meta_items: Sequence[Tuple[str, str]],
    sections: Sequence[Tuple[str, str]],
    refs_headers: Sequence[str],
    refs_rows: Sequence[Sequence[str]],
    footer_note: str,
) -> bytes:
    """بناء مستند Word حديث (.docx) باتجاه RTL كامل."""
    body_parts: List[str] = [
        _w_para(title, bold=True, size_hp=34, color="1F5F78", space_after=80),
        _w_para(subtitle, bold=False, size_hp=20, color="5B6B7C", space_after=180),
    ]

    for k, v in meta_items:
        body_parts.append(_w_para(f"{k}: {v}", bold=False, size_hp=20, color="1C2733", space_after=50, shading="F4F7FA"))

    body_parts.append(_w_para("", space_after=100))
    for heading, content in sections:
        body_parts.append(_w_para(heading, bold=True, size_hp=26, color="1F5F78", space_before=140, space_after=60))
        body_parts.append(_w_para(content or "(غير محدّد)", bold=False, size_hp=22, color="1C2733", space_after=120))

    body_parts.append(_w_para("مراجع الأدلة المختارة من الملف المرفوع", bold=True, size_hp=26, color="1F5F78", space_before=180, space_after=80))
    if refs_rows:
        body_parts.append(_w_table(refs_headers, refs_rows))
    else:
        body_parts.append(_w_para("لم تُختر أدلة رقمية من الملف المرفوع في هذه المسودة.", size_hp=20, color="5B6B7C", space_after=100))

    body_parts.append(_w_para(footer_note, size_hp=18, color="5B6B7C", space_before=200, space_after=0))
    body_parts.append(
        '<w:sectPr><w:bidi/>'
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080" w:header="720" w:footer="720" w:gutter="0"/>'
        '</w:sectPr>'
    )

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f'<w:body>{"".join(body_parts)}</w:body>'
        "</w:document>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
            "</Types>",
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "word/_rels/document.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "word/styles.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:docDefaults><w:rPrDefault><w:rPr>'
            '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>'
            '<w:sz w:val="22"/><w:szCs w:val="22"/>'
            '<w:lang w:val="ar-SA" w:bidi="ar-SA"/>'
            '</w:rPr></w:rPrDefault></w:docDefaults>'
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
            "</w:styles>",
        )
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))

    return buf.getvalue()


# ==================== 3. POWERPOINT (.pptx) ====================

def _ppt_textbox(
    shape_id: int,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    paragraphs: Sequence[Tuple[str, int, bool, str]],
    fill_hex: str = "",
) -> str:
    """مربع نص قابل للتحرير في PowerPoint باتجاه RTL."""
    fill_xml = (
        f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>'
        if fill_hex else "<a:noFill/>"
    )
    p_xmls: List[str] = []
    for txt, sz_pt, bold, color in paragraphs:
        sz = sz_pt * 100
        b_attr = ' b="1"' if bold else ""
        for line in str(txt or "").split("\n"):
            p_xmls.append(
                f'<a:p><a:pPr algn="r" rtl="1"><a:spcAft><a:spcPts val="600"/></a:spcAft></a:pPr>'
                f'<a:r><a:rPr lang="ar-SA" sz="{sz}"{b_attr} dirty="0">'
                f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
                f'<a:latin typeface="Arial"/><a:cs typeface="Arial"/>'
                f'</a:rPr><a:t>{_xml_esc(line)}</a:t></a:r>'
                f'<a:endParaRPr lang="ar-SA" sz="{sz}"/></a:p>'
            )

    return (
        f'<p:sp>'
        f'<p:nvSpPr><p:cNvPr id="{shape_id}" name="{_xml_esc(name)}"/>'
        f'<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'{fill_xml}<a:ln><a:noFill/></a:ln>'
        f'</p:spPr>'
        f'<p:txBody>'
        f'<a:bodyPr wrap="square" lIns="180000" rIns="180000" tIns="120000" bIns="120000" rtlCol="1"/>'
        f'<a:lstStyle/>'
        f'{"".join(p_xmls)}'
        f'</p:txBody>'
        f'</p:sp>'
    )


def build_pptx_bytes(slides_spec: Sequence[Tuple[str, Sequence[Tuple[str, int, bool, str]], str]]) -> bytes:
    """
    بناء عرض PowerPoint (.pptx) حقيقي قابل للتحرير (16:9).
    كل شريحة: (عنوان_الشريحة, فقرات_المحتوى [(نص, حجم_نقطة, عريض, لون_hex)], تذييل).
    """
    slide_w, slide_h = 12192000, 6858000
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        n_slides = len(slides_spec)
        overrides = [
            '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
            '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
            '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
            '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        ]
        pres_sld_ids = []
        pres_rels = [
            '<Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
            '<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
        ]

        for i, (s_title, s_paras, s_footer) in enumerate(slides_spec, start=1):
            overrides.append(
                f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            )
            rid = f"rIdSlide{i}"
            pres_sld_ids.append(f'<p:sldId id="{255 + i}" r:id="{rid}"/>')
            pres_rels.append(
                f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>'
            )

            shapes = [
                # شريط علوي بلون هادئ مع عنوان الشريحة
                _ppt_textbox(
                    2, "SlideTitle",
                    0, 0, slide_w, 1080000,
                    [(s_title, 26, True, "FFFFFF")],
                    fill_hex="1F5F78",
                ),
                # مربع المحتوى القابل للتحرير
                _ppt_textbox(
                    3, "SlideBody",
                    540000, 1340000, slide_w - 1080000, 4700000,
                    s_paras,
                    fill_hex="FFFFFF",
                ),
                # تذييل مختصر
                _ppt_textbox(
                    4, "SlideFooter",
                    540000, 6200000, slide_w - 1080000, 450000,
                    [(s_footer, 11, False, "5B6B7C")],
                ),
            ]
            slide_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:cSld>'
                '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="F4F6F8"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
                '<p:spTree>'
                '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                + "".join(shapes)
                + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
            )
            zf.writestr(f"ppt/slides/slide{i}.xml", slide_xml.encode("utf-8"))
            zf.writestr(
                f"ppt/slides/_rels/slide{i}.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                "</Relationships>",
            )

        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            + "".join(overrides)
            + "</Types>",
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "ppt/presentation.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/></p:sldMasterIdLst>'
            f'<p:sldIdLst>{"".join(pres_sld_ids)}</p:sldIdLst>'
            f'<p:sldSz cx="{slide_w}" cy="{slide_h}" type="screen16x9"/>'
            '<p:notesSz cx="6858000" cy="9144000"/>'
            "</p:presentation>",
        )
        zf.writestr(
            "ppt/_rels/presentation.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(pres_rels)
            + "</Relationships>",
        )
        zf.writestr(
            "ppt/slideMasters/slideMaster1.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            '</p:spTree></p:cSld>'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rIdLayout1"/></p:sldLayoutIdLst>'
            "</p:sldMaster>",
        )
        zf.writestr(
            "ppt/slideMasters/_rels/slideMaster1.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rIdLayout1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "ppt/slideLayouts/slideLayout1.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">'
            '<p:cSld name="Blank"><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            '</p:spTree></p:cSld>'
            "</p:sldLayout>",
        )
        zf.writestr(
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "ppt/theme/theme1.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="CalmTheme">'
            '<a:themeElements>'
            '<a:clrScheme name="Calm">'
            '<a:dk1><a:srgbClr val="1C2733"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
            '<a:dk2><a:srgbClr val="1F5F78"/></a:dk2><a:lt2><a:srgbClr val="F4F6F8"/></a:lt2>'
            '<a:accent1><a:srgbClr val="1F5F78"/></a:accent1><a:accent2><a:srgbClr val="2A7896"/></a:accent2>'
            '<a:accent3><a:srgbClr val="1F6F54"/></a:accent3><a:accent4><a:srgbClr val="9A5B13"/></a:accent4>'
            '<a:accent5><a:srgbClr val="5B6B7C"/></a:accent5><a:accent6><a:srgbClr val="CBD5E1"/></a:accent6>'
            '<a:hlink><a:srgbClr val="1F5F78"/></a:hlink><a:folHlink><a:srgbClr val="5B6B7C"/></a:folHlink>'
            '</a:clrScheme>'
            '<a:fontScheme name="ArabicClean">'
            '<a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface="Arial"/></a:majorFont>'
            '<a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface="Arial"/></a:minorFont>'
            '</a:fontScheme>'
            '<a:fmtScheme name="Simple">'
            '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
            '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
            '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
            '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
            '</a:fmtScheme>'
            '</a:themeElements>'
            '</a:theme>',
        )

    return buf.getvalue()
