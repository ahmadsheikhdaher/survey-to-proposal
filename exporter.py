# -*- coding: utf-8 -*-
"""
مصدّر موحّد لجميع صيغ الردود المنظّفة والمسودة المعدّلة:
- الردود المنظّفة (دون أعمدة المعرّفات أو البيانات الشخصية افتراضياً):
  .xlsx، .csv (UTF-8-SIG)، .md، .json
- المسودة (تأخذ دائماً آخر نسخة عدّلها المستخدم، وخالية من الأسماء والمعرّفات والهواتف والإيميلات):
  .md، .txt، .docx، .xlsx (ورقتان: المسودة + مراجع الأدلة)، .pdf، .pptx
"""

from __future__ import annotations

import csv
import io
import json
from typing import Any, Dict, List, Tuple

from evidence_engine import SOURCE_DISPLAY, sanitize_public_text, validate_context, _build_evidence_items, _section_label
from ooxml_writers import build_docx_bytes, build_pptx_bytes, build_xlsx_bytes, formula_safe_text
from pdf_writer import render_pdf_bytes

PRIVACY_FOOTER = (
    "مصدر الأرقام: الملف المرفوع (دون ادعاء تحقق ميداني). "
    "لا تتضمن هذه المسودة أو مراجعها أي أسماء أو معرّفات أو أرقام هواتف أو عناوين بريد إلكتروني، "
    "ولا تحتوي على ميزانية أو التزام زمني أو قيم أهداف مخترعة."
)

REFS_HEADERS = [
    "الدور التحليلي",
    "العمود / السؤال",
    "الخيار / المؤشر",
    "العدد (n)",
    "المقام (N)",
    "النسبة %",
    "التغطية %",
    "القسم",
    "تعليل الترتيب",
]


# ==================== تصدير الردود المنظّفة ====================

def _response_columns_and_rows(report: Dict[str, Any]) -> Tuple[List[str], List[List[str]]]:
    """
    يُستبعد كل عمود معرّف أو بيانات شخصية/تواصل افتراضياً.
    تُستخدم معرّفات تسلسلية آمنة (R-001...) فقط.
    """
    a_cols = report.get("analytical_columns", [])
    headers = ["رقم تسلسلي"] + [c["header"] for c in a_cols]
    if report.get("summary", {}).get("has_reliable_id"):
        headers.append("مكرّر حسب عمود المعرّف؟")

    rows: List[List[str]] = []
    for rec in report.get("records", []):
        row = [rec["seq_id"]] + [rec["values"].get(c["key"], "") for c in a_cols]
        if report.get("summary", {}).get("has_reliable_id"):
            row.append("نعم" if rec.get("is_duplicate") else "لا")
        rows.append(row)
    return headers, rows


def export_responses_xlsx(report: Dict[str, Any]) -> bytes:
    headers, rows = _response_columns_and_rows(report)
    return build_xlsx_bytes([("الردود المنظفة", headers, rows)])


def export_responses_csv(report: Dict[str, Any]) -> bytes:
    headers, rows = _response_columns_and_rows(report)
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\r\n")
    writer.writerow([formula_safe_text(h) for h in headers])
    for r in rows:
        writer.writerow([formula_safe_text(v) for v in r])
    return ("\ufeff" + buf.getvalue()).encode("utf-8")


def export_responses_markdown(report: Dict[str, Any]) -> bytes:
    headers, rows = _response_columns_and_rows(report)
    blocks: List[str] = [
        "# الردود المنظّفة (من دون أعمدة التعريف أو البيانات الشخصية)",
        f"- **مصدر الأرقام:** {SOURCE_DISPLAY}",
        f"- **عدد الردود:** {report.get('summary', {}).get('total_responses', 0)}",
        "",
    ]
    indent = " " * 6
    for r in rows:
        lines = [f"## {r[0]}"]
        for h, v in zip(headers[1:], r[1:]):
            clean_v = " ".join(str(v or "").splitlines()).strip() or "—"
            lines.append(f"{indent}{h}: {clean_v}")
        blocks.append("\n".join(lines))
    return ("\n\n".join(blocks) + "\n").encode("utf-8")


def export_responses_json(report: Dict[str, Any]) -> bytes:
    headers, rows = _response_columns_and_rows(report)
    items = [dict(zip(headers, r)) for r in rows]
    payload = {
        "source": SOURCE_DISPLAY,
        "sheet_name": report.get("meta", {}).get("sheet_name", ""),
        "header_row": report.get("meta", {}).get("header_row", 1),
        "excluded_personal_columns_count": len(report.get("meta", {}).get("excluded_personal_columns", [])),
        "total_responses": report.get("summary", {}).get("total_responses", 0),
        "has_reliable_id": report.get("summary", {}).get("has_reliable_id", False),
        "duplicate_id_groups": report.get("summary", {}).get("duplicate_id_groups"),
        "records": items,
    }
    return json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")


# ==================== تجهيز بيانات المسودة المعدّلة ====================

def _prepare_draft_bundle(report: Dict[str, Any], payload: Dict[str, Any]) -> Dict[str, Any]:
    context = validate_context(payload)
    all_items, sufficiency = _build_evidence_items(report, context)
    by_id = {it["id"]: it for it in all_items}

    raw_selected = payload.get("selected_evidence") or []
    selected: List[Dict[str, Any]] = []
    seen = set()
    for entry in raw_selected:
        if isinstance(entry, str):
            eid, sec = entry, None
        elif isinstance(entry, dict):
            eid, sec = str(entry.get("id", "")), str(entry.get("section", "")) or None
        else:
            continue
        if eid in seen or eid not in by_id:
            continue
        seen.add(eid)
        it = dict(by_id[eid])
        it["assigned_section"] = sec if sec in ("problem", "importance", "factors", "response_context") else it["default_section"]
        it["assigned_section_label"] = _section_label(it["assigned_section"])
        selected.append(it)

    raw_sec = payload.get("sections") or {}
    sections_list: List[Tuple[str, str]] = [
        ("بيان المشكلة", sanitize_public_text(str(raw_sec.get("problem") or "").strip())),
        ("ليش مهمة", sanitize_public_text(str(raw_sec.get("importance") or "").strip())),
        ("العوائق أو العوامل المحتملة", sanitize_public_text(str(raw_sec.get("factors") or "").strip())),
        ("الهدف والاستجابة المقترحة (يقرّره الفريق)", sanitize_public_text(str(raw_sec.get("response") or "").strip())),
        ("مؤشر نجاح مقترح (يقرّره الفريق)", sanitize_public_text(str(raw_sec.get("indicator") or "").strip())),
    ]

    meta_items: List[Tuple[str, str]] = [
        ("اسم المبادرة", context["initiative_name"]),
        ("المحافظة / النطاق", context["governorates_display"]),
        ("مجال الدعم", context["sector"]),
        ("الفئة المستهدفة", context["target_group"]),
        ("مصدر الأرقام", SOURCE_DISPLAY),
        ("ملاحظات الفريق (سياق فريق)", context["team_notes"]),
    ]
    if context["donor_instructions"]:
        meta_items.append(("تعليمات الجهة الداعمة (كما أدخلها المستخدم)", context["donor_instructions"]))

    refs_rows: List[List[str]] = []
    for it in selected:
        if it.get("is_numeric_summary"):
            refs_rows.append([
                it["role_label"],
                sanitize_public_text(it["header"]),
                sanitize_public_text(f"{it['mean_label']} (الوسيط {it['median']}، المدى {it['min']}–{it['max']})"),
                str(it["count"]),
                f"{it['denominator']} مؤهّل",
                "—",
                it["responded_label"],
                it["assigned_section_label"],
                sanitize_public_text(it["ranking_reason"]),
            ])
        else:
            refs_rows.append([
                it["role_label"],
                sanitize_public_text(it["header"]),
                sanitize_public_text(it["option"]),
                str(it["count"]),
                str(it["denominator"]),
                f"{it['percent']:.1f}%",
                f"{it['coverage_pct']:.1f}%",
                it["assigned_section_label"],
                sanitize_public_text(it["ranking_reason"]),
            ])

    return {
        "title": f"مسودة مبادرة: {context['initiative_name']}",
        "subtitle": f"{context['sector']} — {context['governorates_display']} | {SOURCE_DISPLAY}",
        "meta_items": meta_items,
        "sections": sections_list,
        "refs_rows": refs_rows,
        "selected": selected,
        "context": context,
        "sufficiency": sufficiency,
    }


def export_draft_markdown(report: Dict[str, Any], payload: Dict[str, Any]) -> bytes:
    b = _prepare_draft_bundle(report, payload)
    lines = [f"# {b['title']}", f"*{b['subtitle']}*", "", "## سياق المبادرة"]
    for k, v in b["meta_items"]:
        lines.append(f"- **{k}:** {v}")
    for heading, content in b["sections"]:
        lines.extend(["", f"## {heading}", content or "(غير محدّد)"])
    lines.extend(["", "## مراجع الأدلة المختارة من الملف المرفوع"])
    if b["selected"]:
        for it in b["selected"]:
            small_tag = " [عينة صغيرة — لا يُعمَّم]" if it["small_sample"] else ""
            if it.get("is_numeric_summary"):
                lines.append(
                    f"- **{it['role_label']}** | {sanitize_public_text(it['header'])} | {it['mean_label']} | {it['responded_label']} "
                    f"(الوسيط {it['median']}، المدى {it['min']}–{it['max']}) — "
                    f"القسم: «{it['assigned_section_label']}»{small_tag}"
                )
            else:
                lines.append(
                    f"- **{it['role_label']}** | {sanitize_public_text(it['header'])} | {sanitize_public_text(it['option'])}: "
                    f"{it['count']}/{it['denominator']} ({it['percent']:.1f}%) — تغطية {it['coverage_pct']:.1f}% — "
                    f"القسم: «{it['assigned_section_label']}»{small_tag}"
                )
    else:
        lines.append("- لم تُختر أدلة رقمية من الملف المرفوع في هذه المسودة.")
    lines.extend(["", "---", PRIVACY_FOOTER, ""])
    return "\n".join(lines).encode("utf-8")


def export_draft_txt(report: Dict[str, Any], payload: Dict[str, Any]) -> bytes:
    b = _prepare_draft_bundle(report, payload)
    lines = [b["title"], b["subtitle"], "=" * 60, "", "سياق المبادرة:"]
    for k, v in b["meta_items"]:
        lines.append(f"- {k}: {v}")
    for heading, content in b["sections"]:
        lines.extend(["", heading, "-" * 40, content or "(غير محدّد)"])
    lines.extend(["", "مراجع الأدلة المختارة من الملف المرفوع", "-" * 40])
    if b["selected"]:
        for it in b["selected"]:
            if it.get("is_numeric_summary"):
                lines.append(
                    f"- [{it['role_label']}] {sanitize_public_text(it['header'])} | {it['mean_label']} | {it['responded_label']} "
                    f"(الوسيط {it['median']}، المدى {it['min']}–{it['max']})"
                )
            else:
                lines.append(
                    f"- [{it['role_label']}] {sanitize_public_text(it['header'])} | {sanitize_public_text(it['option'])}: "
                    f"{it['count']}/{it['denominator']} ({it['percent']:.1f}%)"
                )
    else:
        lines.append("- لم تُختر أدلة رقمية من الملف المرفوع في هذه المسودة.")
    lines.extend(["", PRIVACY_FOOTER, ""])
    return "\n".join(lines).encode("utf-8")


def export_draft_docx(report: Dict[str, Any], payload: Dict[str, Any]) -> bytes:
    b = _prepare_draft_bundle(report, payload)
    return build_docx_bytes(
        b["title"],
        b["subtitle"],
        b["meta_items"],
        b["sections"],
        REFS_HEADERS,
        b["refs_rows"],
        PRIVACY_FOOTER,
    )


def export_draft_xlsx(report: Dict[str, Any], payload: Dict[str, Any]) -> bytes:
    b = _prepare_draft_bundle(report, payload)
    draft_rows: List[List[str]] = [["حقل السياق", k, v] for k, v in b["meta_items"]]
    for heading, content in b["sections"]:
        draft_rows.append(["قسم المسودة", heading, content or "(غير محدّد)"])
    draft_rows.append(["ملاحظة", "خصوصية ومصدر", PRIVACY_FOOTER])

    return build_xlsx_bytes([
        ("المسودة", ["التصنيف", "العنوان", "المحتوى"], draft_rows),
        ("مراجع الأدلة", REFS_HEADERS, b["refs_rows"]),
    ])


def export_draft_pdf(report: Dict[str, Any], payload: Dict[str, Any]) -> bytes:
    b = _prepare_draft_bundle(report, payload)
    return render_pdf_bytes(
        b["title"],
        b["subtitle"],
        b["meta_items"],
        b["sections"],
        REFS_HEADERS,
        b["refs_rows"],
        PRIVACY_FOOTER,
    )


def export_draft_pptx(report: Dict[str, Any], payload: Dict[str, Any]) -> bytes:
    """5 شرائح مختصرة قابلة للتحرير: المبادرة، الفجوة، الأثر والعوائق، الاستجابة والمؤشر، ومراجع الأدلة."""
    b = _prepare_draft_bundle(report, payload)
    sec_map = dict(b["sections"])
    ctx = b["context"]

    def _clip(text: str, limit: int = 580) -> str:
        t = (text or "").strip()
        return t if len(t) <= limit else t[:limit].rstrip() + " ..."

    slide1_paras = [
        (ctx["initiative_name"], 24, True, "1F5F78"),
        (f"المحافظة: {ctx['governorates_display']}", 16, False, "1C2733"),
        (f"مجال الدعم: {ctx['sector']}", 16, False, "1C2733"),
        (f"الفئة المستهدفة: {ctx['target_group']}", 16, False, "1C2733"),
        (f"ملاحظات الفريق: {_clip(ctx['team_notes'], 260)}", 14, False, "5B6B7C"),
    ]
    slide2_paras = [
        ("بيان المشكلة (الفجوة)", 18, True, "1F5F78"),
        (_clip(sec_map.get("بيان المشكلة", ""), 650), 14, False, "1C2733"),
    ]
    slide3_paras = [
        ("الأهمية والأثر المقاس", 17, True, "1F5F78"),
        (_clip(sec_map.get("ليش مهمة", ""), 320), 13, False, "1C2733"),
        ("العوائق أو العوامل المحتملة", 17, True, "1F5F78"),
        (_clip(sec_map.get("العوائق أو العوامل المحتملة", ""), 320), 13, False, "1C2733"),
    ]
    slide4_paras = [
        ("الهدف والاستجابة المقترحة (يقرّره الفريق)", 17, True, "1F5F78"),
        (_clip(sec_map.get("الهدف والاستجابة المقترحة (يقرّره الفريق)", ""), 300), 13, False, "1C2733"),
        ("مؤشر نجاح مقترح (يقرّره الفريق)", 17, True, "1F5F78"),
        (_clip(sec_map.get("مؤشر نجاح مقترح (يقرّره الفريق)", ""), 300), 13, False, "1C2733"),
    ]
    if b["selected"]:
        refs_paras = []
        for it in b["selected"][:10]:
            if it.get("is_numeric_summary"):
                line_txt = f"• [{it['role_label']}] {sanitize_public_text(it['header'])} | {it['mean_label']} | {it['responded_label']}"
            else:
                line_txt = (
                    f"• [{it['role_label']}] {sanitize_public_text(it['header'])} | {sanitize_public_text(it['option'])}: "
                    f"{it['count']}/{it['denominator']} ({it['percent']:.1f}%)"
                )
            refs_paras.append((line_txt, 12, False, "1C2733"))
        if len(b["selected"]) > 10:
            refs_paras.append((f"(+ {len(b['selected']) - 10} مرجع إضافي متوفر في ملف Word/Excel/PDF)", 11, False, "5B6B7C"))
    else:
        refs_paras = [("لم تُختر أدلة رقمية من الملف المرفوع في هذه المسودة.", 14, False, "5B6B7C")]

    footer = f"{SOURCE_DISPLAY} — دون أسماء أو معرّفات أو بيانات تواصل"
    return build_pptx_bytes([
        ("١. المبادرة", slide1_paras, footer),
        ("٢. الفجوة", slide2_paras, footer),
        ("٣. الأثر والعوائق", slide3_paras, footer),
        ("٤. الاستجابة والمؤشر", slide4_paras, footer),
        ("٥. مراجع الأدلة", refs_paras, footer),
    ])
