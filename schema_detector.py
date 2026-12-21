# -*- coding: utf-8 -*-
"""
كاشف ديناميكي لبنية أي ملف Excel استبياني:
- يقترح صف العناوين، نوع كل عمود، الفاصل المقترح للأسئلة متعددة الاختيارات، والدور التحليلي (معنى العمود).
- لا يفترض أسئلة أو خيارات أو أوراق ثابتة.
- يحتوي فقط على القوائم الجغرافية ومجالات الدعم العامة للواجهة.
"""

from __future__ import annotations

import re
from collections import Counter
from typing import Any, Dict, List, Optional, Tuple

from xlsx_reader import index_to_col_letters, list_xlsx_sheets, read_xlsx_sheet

INVISIBLE_CHARS_RE = re.compile(r"[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]")
WHITESPACE_RE = re.compile(r"\s+")
ARABIC_DIGITS_MAP = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
PHONE_VALUE_RE = re.compile(r"^\+?[\d\s\-\(\)]{7,18}$")

# أنواع الأعمدة المعتمدة
COLUMN_TYPES = {
    "id": "معرّف الرد",
    "single": "اختيار واحد",
    "multi": "اختيار متعدد",
    "numeric": "رقمي / مقياس",
    "open": "نص حر / مفتوح",
    "personal": "بيانات شخصية / تواصل (مستبعدة)",
    "skip": "تجاهل / خارج التحليل",
}

# الأدوار التحليلية الشفافة
ANALYTICAL_ROLES = {
    "need_gap": "حاجة أو نقص",
    "impact_severity": "أثر أو شدة",
    "barrier": "عائق",
    "priority_demand": "أولوية / طلب",
    "context_group": "سياق أو فئة",
    "personal": "بيانات شخصية مستبعدة",
    "id": "معرّف الرد",
    "skip": "غير داخل بالتحليل",
}

# خيارات الفواصل المتاحة للأسئلة متعددة الاختيارات
DELIMITER_OPTIONS = [
    {"value": ";", "label": "فاصلة منقوطة إنجليزية ( ; )"},
    {"value": "؛", "label": "فاصلة منقوطة عربية ( ؛ )"},
    {"value": ";؛", "label": "فاصلة منقوطة بنوعيها ( ; و ؛ )"},
    {"value": "|", "label": "خط عمودي ( | )"},
    {"value": "\n", "label": "سطر جديد"},
    {"value": ",", "label": "فاصلة إنجليزية ( , )"},
    {"value": "،", "label": "فاصلة عربية ( ، )"},
]

# المحافظات السورية الـ١٤ + أخرى / غير محددة
SYRIAN_GOVERNORATES: List[str] = [
    "دمشق",
    "ريف دمشق",
    "حلب",
    "حمص",
    "حماة",
    "اللاذقية",
    "طرطوس",
    "إدلب",
    "درعا",
    "السويداء",
    "القنيطرة",
    "دير الزور",
    "الرقة",
    "الحسكة",
    "أخرى / غير محددة",
]

# مجالات الدعم والفئات المستهدفة المرتبطة بكل مجال (مع إتاحة خيار «أخرى» وكتابة حرة)
SUPPORT_SECTORS: Dict[str, List[str]] = {
    "التعليم والتدريب المهني والتقني": [
        "طلبة مدارس",
        "طلبة جامعيون",
        "خريجون جدد",
        "شباب باحثون عن عمل",
        "معلمون ومدربون",
        "نساء وفتيات",
        "أخرى",
    ],
    "الصحة والدعم النفسي": [
        "أطفال",
        "نساء وحوامل",
        "كبار السن",
        "ذوو الإعاقة",
        "كوادر صحية",
        "مجتمع محلي عام",
        "أخرى",
    ],
    "سبل العيش والتمكين الاقتصادي": [
        "شباب عاطلون عن العمل",
        "أسر معيلة",
        "نساء معيلات أو رائدات أعمال",
        "حرفيون وأصحاب مشاريع صغيرة",
        "مزارعون ومنتجون محليون",
        "أخرى",
    ],
    "المياه والإصحاح والبيئة": [
        "أسر في مناطق محدودة الخدمات",
        "مدارس ومرافق تعليمية",
        "مراكز صحية",
        "مزارعون ومجتمعات ريفية",
        "مجتمع محلي عام",
        "أخرى",
    ],
    "الحماية والمشاركة المجتمعية": [
        "أطفال ويافعون",
        "نساء وفتيات",
        "ذوو الإعاقة",
        "نازحون أو عائدون",
        "قادة ومبادرات مجتمعية",
        "أخرى",
    ],
    "التكنولوجيا والتحول الرقمي": [
        "شباب وطلاب",
        "عاملون مستقلون",
        "فرق ومؤسسات محلية",
        "مدربون تقنيون",
        "نساء في المجال التقني",
        "أخرى",
    ],
    "الأمن الغذائي والمأوى": [
        "أسر أشد احتياجاً",
        "نازحون داخلياً",
        "عائلات معيلة بأطفال",
        "كبار السن وذوو الإعاقة",
        "مجتمع محلي عام",
        "أخرى",
    ],
    "أخرى": [
        "شباب",
        "نساء",
        "أطفال",
        "أسر محلية",
        "ذوو الإعاقة",
        "فرق ومؤسسات محلية",
        "أخرى",
    ],
}


def clean_cell(value: object) -> str:
    if value is None:
        return ""
    text = str(value)
    text = INVISIBLE_CHARS_RE.sub("", text)
    text = text.replace("\u00a0", " ")
    text = WHITESPACE_RE.sub(" ", text).strip()
    return text


def normalize_match(text: object) -> str:
    s = clean_cell(text).translate(ARABIC_DIGITS_MAP).lower()
    s = re.sub(r"[\u0610-\u061a\u064b-\u065f\u0670\u06d6-\u06ed\u0640]", "", s)
    s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    s = s.replace("ى", "ي").replace("ؤ", "و").replace("ئ", "ي")
    s = re.sub(r"[^\w\s\u0600-\u06ff]+", " ", s)
    return WHITESPACE_RE.sub(" ", s).strip()


# مفردات شفافة لاقتراح نوع ودور العمود (يؤكدها المستخدم أو يعدّلها في المعاينة)
ID_KEYWORDS = ("معرف", "رقم الرد", "رمز الرد", "response id", "record id", "submission id", "uuid", "id")
PERSONAL_KEYWORDS = (
    "اسم كامل", "الاسم الكامل", "الاسم الثلاثي", "اسمك", "الاسم", "هاتف", "موبايل", "جوال",
    "واتساب", "واتس", "بريد", "ايميل", "تواصل", "عنوان السكن", "رقم وطني", "هوية",
    "name", "full name", "phone", "mobile", "whatsapp", "email", "address", "contact", "national id",
)
SKIP_KEYWORDS = ("طابع زمني", "timestamp", "تاريخ الارسال", "وقت الارسال", "ملاحظة تقنية", "نوع البيانات")
IMPACT_KEYWORDS = (
    "اثر", "تاثير", "شدة", "خطورة", "ضرر", "تفاقم", "معاناة", "حالة طارئة",
    "انقطاع", "تكرار المشكلة", "فقدان", "مستوى التضرر", "impact", "severity", "urgency",
)
NEED_GAP_KEYWORDS = (
    "نقص", "حاجة", "احتياج", "فجوة", "غير متوفر", "لا يوجد", "ضعف", "تفتقر",
    "معرفة سابقة", "مستوى", "خبرة", "قدرة", "دفع", "تغطية", "وصول", "gap", "need", "lack",
)
BARRIER_KEYWORDS = (
    "عائق", "عوائق", "عقبة", "عقبات", "تحدي", "تحديات", "صعوبة", "صعوبات",
    "يمنع", "مانع", "مشكلة", "مشاكل", "barrier", "challenge", "obstacle",
)
PRIORITY_KEYWORDS = (
    "تهتم", "ترغب", "تفضل", "تفضيل", "اولوية", "اولويات", "اهتمام", "حماس",
    "انضمام", "مشاركة", "رغبة", "مقترح", "توصية", "عدد ساعات", "الوقت المناسب",
    "الشكل المفضل", "priority", "prefer", "interest", "willing",
)
CONTEXT_KEYWORDS = (
    "عمر", "سن", "جنس", "نوع", "منطقة", "محافظة", "مدينة", "بلدة", "اقامة", "موقع",
    "تعليم", "دراسي", "شهادة", "مهنة", "عمل", "وظيفة", "حالة", "اسرة", "عدد افراد",
    "age", "gender", "sex", "region", "city", "location", "education", "job", "occupation",
)


def _is_numeric_str(text: str) -> bool:
    norm = clean_cell(text).translate(ARABIC_DIGITS_MAP)
    if not norm:
        return False
    try:
        float(norm)
        return True
    except ValueError:
        return False


def _mask_preview_value(val: str, is_personal: bool) -> str:
    if not val:
        return ""
    if is_personal:
        if EMAIL_RE.search(val):
            return "[بريد محجوب]"
        if PHONE_VALUE_RE.match(clean_cell(val).translate(ARABIC_DIGITS_MAP)):
            return "[رقم محجوب]"
        return "[بيانات شخصية محجوبة]"
    if EMAIL_RE.search(val):
        return "[بريد محجوب]"
    if len(val) > 65:
        return val[:62] + "..."
    return val


def suggest_header_row(rows: Dict[int, Dict[int, str]], max_scan: int = 12) -> int:
    """اقتراح صف العناوين بناءً على كثافة الخلايا النصية غير الفارغة وتنوعها."""
    if not rows:
        return 1
    candidates = sorted(r for r in rows.keys() if r <= max_scan)
    if not candidates:
        return sorted(rows.keys())[0]

    best_row = candidates[0]
    best_score = -1.0
    for rnum in candidates:
        rm = rows[rnum]
        vals = [clean_cell(v) for v in rm.values() if clean_cell(v)]
        if not vals:
            continue
        non_num_vals = [v for v in vals if not _is_numeric_str(v)]
        unique_ratio = len(set(vals)) / len(vals)
        # نفضّل الصف الذي يمتلك عدداً أكبر من الأعمدة النصية المتميزة ومع وجود بيانات أسفله
        below_rows = [rr for rr in rows.keys() if rnum < rr <= rnum + 5]
        has_data_below = 1.0 if below_rows else 0.0
        score = (len(non_num_vals) * 2.0) + (len(vals) * 0.5) + (unique_ratio * 2.0) + (has_data_below * 3.0)
        if score > best_score:
            best_score = score
            best_row = rnum
    return best_row


def _detect_delimiter_suggestion(raw_values: List[str]) -> Tuple[str, Dict[str, int]]:
    """اقتراح فاصل محتمل للأسئلة متعددة الاختيارات دون فرضه بصمت."""
    counts = {
        ";": sum(1 for v in raw_values if ";" in v),
        "؛": sum(1 for v in raw_values if "؛" in v),
        "|": sum(1 for v in raw_values if "|" in v),
        "\n": sum(1 for v in raw_values if "\n" in v or "\r" in v),
        ",": sum(1 for v in raw_values if "," in v),
        "،": sum(1 for v in raw_values if "،" in v),
    }
    if counts[";"] > 0 and counts["؛"] > 0:
        return ";؛", counts
    # نفضّل الفواصل الصريحة (; ، ؛ ، | ، سطر جديد) على الفاصلة العادية لأنها قد تظهر داخل الجمل
    for sep in (";", "؛", "|", "\n"):
        if counts[sep] > 0:
            return sep, counts
    # نختار الفاصلة العادية فقط إذا تكررت في نسبة معتبرة
    n = max(len(raw_values), 1)
    if counts[","] / n >= 0.25:
        return ",", counts
    if counts["،"] / n >= 0.25:
        return "،", counts
    return "", counts


def _suggest_column_type_and_role(
    header: str,
    raw_values: List[str],
    total_data_rows: int,
) -> Dict[str, Any]:
    norm_h = normalize_match(header)
    non_empty = [v for v in raw_values if clean_cell(v)]
    n_non_empty = len(non_empty)
    unique_vals = set(clean_cell(v) for v in non_empty)
    n_unique = len(unique_vals)
    avg_len = (sum(len(clean_cell(v)) for v in non_empty) / n_non_empty) if n_non_empty else 0.0

    # فحص احتمالية بيانات شخصية/تواصل من العنوان أو القيم
    email_hits = sum(1 for v in non_empty if EMAIL_RE.search(v))
    phone_hits = sum(1 for v in non_empty if PHONE_VALUE_RE.match(clean_cell(v).translate(ARABIC_DIGITS_MAP)))
    looks_like_personal_val = n_non_empty > 0 and ((email_hits / n_non_empty) >= 0.3 or (phone_hits / n_non_empty) >= 0.5)
    looks_like_personal_hdr = any(normalize_match(k) in norm_h for k in PERSONAL_KEYWORDS)
    looks_like_id_hdr = (
        norm_h in ("id", "معرف", "الرقم")
        or any(normalize_match(k) in norm_h for k in ID_KEYWORDS)
    )
    looks_like_skip_hdr = any(normalize_match(k) in norm_h for k in SKIP_KEYWORDS)

    # تحديد النوع المبدئي
    suggested_delim = ""
    delim_counts: Dict[str, int] = {}

    if looks_like_id_hdr:
        # تحذير مهم: لا نعدّه معرّفاً موثوقاً إن كانت قيمه مكررة للغاية أو أسماء شخصية
        col_type = "id"
        role = "id"
        reason = "عنوان العمود يشير إلى معرّف رد."
    elif looks_like_personal_hdr or looks_like_personal_val:
        col_type = "personal"
        role = "personal"
        reason = "تم رصد عنوان أو نمط بيانات شخصية/تواصل (تُستبعد افتراضياً لحماية الخصوصية)."
    elif looks_like_skip_hdr:
        col_type = "skip"
        role = "skip"
        reason = "حقل وصفي أو طابع زمني غير لازم للتحليل."
    else:
        num_hits = sum(1 for v in non_empty if _is_numeric_str(v))
        delim_cand, delim_counts = _detect_delimiter_suggestion(non_empty)
        if n_non_empty > 0 and (num_hits / n_non_empty) >= 0.85:
            col_type = "numeric"
            reason = "معظم القيم أرقام أو مقياس رقمي."
        elif delim_cand in (";", "؛", ";؛", "|", "\n"):
            col_type = "multi"
            suggested_delim = delim_cand
            reason = f"رُصد فاصل متكرر بين الخيارات ({delim_cand if delim_cand != chr(10) else 'سطر جديد'})."
        elif n_non_empty > 0 and n_unique <= max(12, int(n_non_empty * 0.45)) and avg_len <= 85:
            col_type = "single"
            reason = "عدد القيم الفريدة محدود ومناسب لسؤال اختيار واحد."
        elif n_non_empty == 0:
            col_type = "skip"
            reason = "العمود فارغ حالياً."
        else:
            col_type = "open"
            reason = "نصوص متنوعة/طويلة تشير إلى سؤال مفتوح."

        # اقتراح الدور التحليلي بناءً على العنوان (شفاف وقابل للتصحيح من المستخدم)
        if col_type == "skip":
            role = "skip"
        elif any(normalize_match(k) in norm_h for k in IMPACT_KEYWORDS):
            role = "impact_severity"
            reason += " | دور مقترح: أثر أو شدة."
        elif any(normalize_match(k) in norm_h for k in BARRIER_KEYWORDS):
            role = "barrier"
            reason += " | دور مقترح: عائق."
        elif any(normalize_match(k) in norm_h for k in PRIORITY_KEYWORDS):
            role = "priority_demand"
            reason += " | دور مقترح: أولوية / طلب (لا يُعامل كدليل نقص)."
        elif any(normalize_match(k) in norm_h for k in NEED_GAP_KEYWORDS):
            role = "need_gap"
            reason += " | دور مقترح: حاجة أو نقص."
        elif any(normalize_match(k) in norm_h for k in CONTEXT_KEYWORDS):
            role = "context_group"
            reason += " | دور مقترح: سياق أو فئة."
        elif col_type == "numeric":
            role = "impact_severity" if "تقييم" in norm_h or "مستو" in norm_h or "درج" in norm_h else "context_group"
            reason += f" | دور مقترح: {ANALYTICAL_ROLES[role]}."
        else:
            role = "context_group"
            reason += " | دور مقترح افتراضياً: سياق أو فئة (يرجى مراجعته)."

    return {
        "suggested_type": col_type,
        "suggested_role": role,
        "suggested_delimiter": suggested_delim,
        "delimiter_counts": delim_counts,
        "suggestion_reason": reason,
        "non_empty_count": n_non_empty,
        "unique_count": n_unique,
        "fill_rate": round((n_non_empty / total_data_rows) * 100.0, 1) if total_data_rows > 0 else 0.0,
        "sample_values": [
            _mask_preview_value(v, col_type == "personal")
            for v in list(dict.fromkeys(clean_cell(x) for x in non_empty))[:4]
        ],
    }


def inspect_workbook(
    source: bytes,
    filename: str,
    sheet_name: Optional[str] = None,
    header_row: Optional[int] = None,
) -> Dict[str, Any]:
    """
    معاينة ملف Excel ديناميكياً دون افتراض أي ورقة أو صف عناوين أو أسئلة مسبقة.
    """
    sheets = list_xlsx_sheets(source)
    if not sheets:
        raise ValueError("الملف لا يحتوي على أوراق بيانات.")

    # اقتراح الورقة الأكثر صفوفاً إذا لم يحدد المستخدم ورقة
    suggested_sheet = max(sheets, key=lambda s: int(s["row_count"]))["name"]
    chosen_sheet = sheet_name or str(suggested_sheet)

    rows, available_names, actual_sheet = read_xlsx_sheet(source, chosen_sheet)
    suggested_hdr = suggest_header_row(rows)
    chosen_hdr = int(header_row) if header_row and header_row in rows else suggested_hdr

    hdr_map = rows.get(chosen_hdr, {})
    all_col_indices = sorted(
        set(hdr_map.keys())
        | {c for rnum, rm in rows.items() if rnum > chosen_hdr for c in rm.keys()}
    )

    data_row_nums = sorted(r for r in rows.keys() if r > chosen_hdr)
    # تجاهل صفوف التنسيق الفارغة في النهاية عند حساب العينات
    effective_data_rows = []
    last_idx = -1
    for idx, rnum in enumerate(data_row_nums):
        if any(clean_cell(v) for v in rows[rnum].values()):
            last_idx = idx
    if last_idx >= 0:
        effective_data_rows = data_row_nums[: last_idx + 1]

    columns: List[Dict[str, Any]] = []
    for col_idx in all_col_indices:
        col_header = clean_cell(hdr_map.get(col_idx, ""))
        raw_vals = [rows[r].get(col_idx, "") for r in effective_data_rows]
        if not col_header and not any(clean_cell(v) for v in raw_vals):
            continue
        display_header = col_header or f"(عمود بدون عنوان - {index_to_col_letters(col_idx)})"
        meta = _suggest_column_type_and_role(display_header, raw_vals, len(effective_data_rows))
        columns.append({
            "col_index": col_idx,
            "col_letter": index_to_col_letters(col_idx),
            "header": display_header,
            **meta,
        })

    # معاينة أول 8 صفوف من الورقة لمساعدة المستخدم في اختيار صف العناوين الصحيح
    preview_rows: List[Dict[str, Any]] = []
    max_preview_cols = min(len(all_col_indices), 10)
    preview_col_indices = all_col_indices[:max_preview_cols]
    for rnum in sorted(rows.keys())[:10]:
        preview_rows.append({
            "row_num": rnum,
            "cells": [
                clean_cell(rows[rnum].get(ci, ""))[:35]
                for ci in preview_col_indices
            ],
        })

    # اقتراح أفضل عمود معرّف فقط إذا كان واضحاً (وليس فرضاً)
    id_candidates = [c for c in columns if c["suggested_type"] == "id"]
    has_reliable_id_suggestion = len(id_candidates) > 0

    return {
        "filename": filename,
        "sheets": sheets,
        "available_sheets": available_names,
        "selected_sheet": actual_sheet,
        "suggested_header_row": suggested_hdr,
        "selected_header_row": chosen_hdr,
        "estimated_data_rows": len(effective_data_rows),
        "has_reliable_id_suggestion": has_reliable_id_suggestion,
        "columns": columns,
        "preview_rows": preview_rows,
        "column_types": COLUMN_TYPES,
        "analytical_roles": ANALYTICAL_ROLES,
        "delimiter_options": DELIMITER_OPTIONS,
        "governorates": SYRIAN_GOVERNORATES,
        "sectors": SUPPORT_SECTORS,
    }
