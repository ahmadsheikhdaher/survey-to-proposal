# -*- coding: utf-8 -*-
"""
محرّك الأدلة وتوليد مسودة المقترح الديناميكية:
- يحلّل جميع الأعمدة التحليلية (لا أول ثلاثة فقط).
- يرتّب الأدلة داخل كل مجموعة بحسب: ملاءمة مجال الدعم والفئة المستهدفة ← قوة التغطية ← التكرار ← أثر/شدة موثّقة إن وُجدت.
- لا يخلط بين الرغبة/الطلب ودليل النقص، ولا بين التكرار ودليل الشدة.
- يحمي العينات الصغيرة (أقل من 5) ولا يعمّم عليها.
- يعرض «البيانات ما بتكفي» عند غياب مؤشرات أثر أو عوائق، ولا يخترع ميزانية أو جدولاً زمنياً أو هدفاً رقمياً.
"""

from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Tuple

from analyzer import SMALL_SAMPLE_THRESHOLD
from schema_detector import ANALYTICAL_ROLES, clean_cell, normalize_match

SOURCE_DISPLAY = "الملف المرفوع (دون ادعاء تحقق ميداني)"

# مفردات ربط شفافة بين مجالات الدعم والنصوص لإبراز الملاءمة وتفسير سبب الترتيب
SECTOR_KEYWORDS: Dict[str, Tuple[str, ...]] = {
    "التعليم والتدريب المهني والتقني": (
        "تعليم", "تدريب", "دورة", "دورات", "ورشة", "ورشات", "مهار", "مدرس", "جامع", "طالب", "طلاب", "خريج", "شهاد", "مناهج", "معلم",
    ),
    "الصحة والدعم النفسي": (
        "صح", "طبي", "علاج", "دواء", "نفسي", "رعاية", "مشفى", "عياد", "تغذي", "توعية صح", "اسعاف",
    ),
    "سبل العيش والتمكين الاقتصادي": (
        "عمل", "وظيف", "دخل", "رزق", "مهن", "مشروع", "مشاريع", "تمويل", "قرض", "اجر", "راتب", "تكلفة", "دفع", "اقتصاد", "زراع", "حرف",
    ),
    "المياه والإصحاح والبيئة": (
        "ماء", "مياه", "صرف", "نظاف", "بيئ", "نفاي", "خزان", "تعقيم", "شرب", "تلوث", "طاقة", "كهرب",
    ),
    "الحماية والمشاركة المجتمعية": (
        "حماي", "امن", "امان", "عنف", "حقوق", "قانون", "مشارك", "تطوع", "مجتمع", "دمج", "مناصرة", "نساء", "طفل", "اطفال", "اعاق",
    ),
    "التكنولوجيا والتحول الرقمي": (
        "تقني", "انترنت", "حاسوب", "كمبيوتر", "برمج", "رقمي", "تطبيق", "موقع", "بيانات", "ذكاء اصطناعي", "امن سيبراني", "اجهزة", "كهرب",
    ),
    "الأمن الغذائي والمأوى": (
        "غذاء", "طعام", "خبز", "سلة", "ماوى", "سكن", "خيم", "تدفئ", "ايجار", "منزل", "اغاث",
    ),
}

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
PHONE_RE = re.compile(r"(?:\+?963|00963|09)\d{7,10}")
LONG_DIGITS_RE = re.compile(r"\b\d{9,}\b")


class DraftValidationError(Exception):
    def __init__(self, message: str, missing_inputs: Optional[List[str]] = None):
        super().__init__(message)
        self.message = message
        self.missing_inputs = missing_inputs or []


def sanitize_public_text(text: object) -> str:
    """إزالة أي بريد أو رقم هاتف محتمل من نصوص المسودة ومراجعها."""
    s = "" if text is None else str(text)
    s = EMAIL_RE.sub("[محجوب للخصوصية]", s)
    s = PHONE_RE.sub("[محجوب للخصوصية]", s)
    s = LONG_DIGITS_RE.sub("[محجوب للخصوصية]", s)
    return s


def _extract_target_keywords(target_group: str, sector: str) -> List[str]:
    base_kws = list(SECTOR_KEYWORDS.get(sector, ()))
    norm_tg = normalize_match(target_group)
    stop_words = {"في", "من", "الى", "إلى", "على", "عن", "مع", "او", "أو", "ال", "فئة", "مستهدفة", "اخرى", "أخرى", "غير", "محددة"}
    tg_tokens = [t for t in norm_tg.split() if len(t) >= 3 and t not in stop_words]
    return list(dict.fromkeys(base_kws + tg_tokens))


def _compute_relevance(
    header: str,
    option_label: str,
    keywords: List[str],
) -> Tuple[int, List[str]]:
    if not keywords:
        return 0, []
    combined = normalize_match(f"{header} {option_label}")
    matched: List[str] = []
    for kw in keywords:
        nkw = normalize_match(kw)
        if nkw and nkw in combined:
            matched.append(kw)
    return len(matched), matched[:5]


def _default_section_for_role(role: str) -> str:
    if role == "need_gap":
        return "problem"
    if role == "impact_severity":
        return "importance"
    if role == "barrier":
        return "factors"
    if role == "priority_demand":
        return "response_context"
    return "problem"


def _section_label(sec: str) -> str:
    return {
        "problem": "بيان المشكلة",
        "importance": "ليش مهمة",
        "factors": "العوائق أو العوامل المحتملة",
        "response_context": "سياق الاستجابة (أولوية/طلب)",
    }.get(sec, "بيان المشكلة")


def validate_context(payload: Dict[str, Any]) -> Dict[str, Any]:
    initiative_name = clean_cell(payload.get("initiative_name"))
    raw_govs = payload.get("governorates") or []
    if isinstance(raw_govs, str):
        governorates = [clean_cell(raw_govs)] if clean_cell(raw_govs) else []
    else:
        governorates = [clean_cell(g) for g in raw_govs if clean_cell(g)]
    gov_other = clean_cell(payload.get("governorate_other"))
    sector = clean_cell(payload.get("sector"))
    sector_other = clean_cell(payload.get("sector_other"))
    target_group = clean_cell(payload.get("target_group"))
    target_other = clean_cell(payload.get("target_other"))
    team_notes = str(payload.get("team_notes") or "").strip()
    donor_instructions = str(payload.get("donor_instructions") or "").strip()

    missing: List[str] = []
    if not initiative_name:
        missing.append("اسم المبادرة")
    if not governorates:
        missing.append("المحافظة السورية (اختر واحدة أو أكثر أو «أخرى / غير محددة»)")
    if not sector:
        missing.append("مجال الدعم")
    elif sector == "أخرى" and not sector_other:
        missing.append("توضيح مجال الدعم (عند اختيار «أخرى»)")
    if not target_group:
        missing.append("الفئة المستهدفة")
    elif target_group == "أخرى" and not target_other:
        missing.append("توضيح الفئة المستهدفة (عند اختيار «أخرى»)")
    if not team_notes:
        missing.append("ملاحظات الفريق عن التحدي")

    if missing:
        raise DraftValidationError(
            "يرجى استكمال المدخلات الأساسية التالية: " + "، ".join(missing) + ".",
            missing,
        )

    effective_sector = sector_other if sector == "أخرى" else sector
    effective_target = target_other if target_group == "أخرى" else target_group
    gov_display_list = list(governorates)
    if "أخرى / غير محددة" in gov_display_list and gov_other:
        gov_display_list = [
            f"أخرى ({gov_other})" if g == "أخرى / غير محددة" else g
            for g in gov_display_list
        ]
    gov_display = "، ".join(gov_display_list)

    return {
        "initiative_name": sanitize_public_text(initiative_name),
        "governorates": gov_display_list,
        "governorates_display": sanitize_public_text(gov_display),
        "sector": sanitize_public_text(effective_sector),
        "target_group": sanitize_public_text(effective_target),
        "team_notes": sanitize_public_text(team_notes),
        "donor_instructions": sanitize_public_text(donor_instructions),
        "source_label": SOURCE_DISPLAY,
    }


def _build_evidence_items(
    report: Dict[str, Any],
    context: Dict[str, Any],
) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """
    يبني ويصنّف ويرتّب كل الأدلة المرشّحة من جميع الأعمدة التحليلية.
    """
    keywords = _extract_target_keywords(context["target_group"], context["sector"])
    all_items: List[Dict[str, Any]] = []
    threshold = int(report.get("meta", {}).get("small_sample_threshold", SMALL_SAMPLE_THRESHOLD))

    role_counts = {
        "need_gap": 0,
        "impact_severity": 0,
        "barrier": 0,
        "priority_demand": 0,
        "context_group": 0,
    }

    for q in report.get("questions", []):
        role = q["role"]
        if role not in role_counts:
            continue
        if q["valid_count"] <= 0:
            continue
        role_counts[role] += 1

        denom = int(q["denominator"])
        coverage = float(q["coverage_pct"])
        ctype = q["col_type"]

        # للأعمدة الرقمية نضيف ملخص المتوسط منفصلاً عن عدد من أجابوا (دون وضع نسبة 100% بجانب المتوسط)
        if ctype == "numeric" and q.get("extra", {}).get("mean") is not None:
            mean_v = q["extra"]["mean"]
            med_v = q["extra"]["median"]
            min_v = q["extra"]["min"]
            max_v = q["extra"]["max"]
            scale_max = q["extra"].get("scale_max")
            rel_score, matched_kws = _compute_relevance(q["header"], "متوسط مقياس", keywords)
            is_small = q["valid_count"] < threshold
            scale_part = f" من {scale_max}" if scale_max is not None else ""
            mean_label = (
                f"متوسط الشدّة: {mean_v}{scale_part}"
                if role == "impact_severity"
                else f"المتوسط: {mean_v}{scale_part}"
            )
            responded_label = f"جاوبوا: {q['valid_count']} من أصل {q['eligible_count']} مؤهّلين"
            label = f"{mean_label} (الوسيط {med_v}، المدى {min_v}–{max_v})"
            ref_text = f"{q['header']} | {mean_label} | {responded_label} | الوسيط: {med_v}، المدى: {min_v}–{max_v}"
            reason_parts = [
                f"ملاءمة المجال/الفئة: {rel_score} تطابق" + (f" ({'، '.join(matched_kws)})" if matched_kws else ""),
                responded_label,
                "ملخص مقياس رقمي منفصل عن عدد المجيبين (لا تُخلط النسبة بالمتوسط)",
            ]
            if role == "impact_severity":
                reason_parts.append("أثر/شدة موثّقة في مقياس رقمي")
            if is_small:
                reason_parts.append(f"عينة صغيرة (<{threshold}) — لا يُعمَّم ولا يُقترح تلقائياً")

            all_items.append({
                "id": f"{q['key']}::__numeric_mean__",
                "col_key": q["key"],
                "col_index": q["col_index"],
                "header": q["header"],
                "col_type": ctype,
                "role": role,
                "role_label": ANALYTICAL_ROLES[role],
                "option": label,
                "is_numeric_summary": True,
                "mean": mean_v,
                "median": med_v,
                "min": min_v,
                "max": max_v,
                "scale_max": scale_max,
                "mean_label": mean_label,
                "responded_label": responded_label,
                "valid_count": q["valid_count"],
                "count": q["valid_count"],
                "denominator": q["eligible_count"],
                "percent": coverage,
                "eligible_count": q["eligible_count"],
                "coverage_pct": coverage,
                "missing_count": q["missing_count"],
                "has_condition": q["has_condition"],
                "condition_label": q["condition_label"],
                "is_multi": False,
                "small_sample": is_small,
                "relevance_score": rel_score,
                "matched_keywords": matched_kws,
                "impact_bonus": 1 if role == "impact_severity" else 0,
                "ranking_reason": " · ".join(reason_parts),
                "default_section": _default_section_for_role(role),
                "suggested": (not is_small) and (role in ("need_gap", "impact_severity", "barrier", "priority_demand")),
                "ref_text": sanitize_public_text(ref_text),
            })

        # خيارات الفئات / القيم / تجميعات النص الحر
        for idx, r in enumerate(q.get("rows", [])):
            if r.get("is_unmatched"):
                continue
            cnt = int(r["count"])
            pct = float(r["percent"])
            opt_label = sanitize_public_text(r["label"])
            is_small = cnt < threshold or q["valid_count"] < threshold
            rel_score, matched_kws = _compute_relevance(q["header"], opt_label, keywords)
            impact_bonus = 1 if (role == "impact_severity" and not is_small) else 0

            # بناء تعليل شفاف لسبب الترتيب
            reasons: List[str] = []
            if rel_score > 0:
                reasons.append(f"ملاءمة للمجال/الفئة ({'، '.join(matched_kws)})")
            else:
                reasons.append("بدون تطابق لفظي مباشر مع كلمات المجال/الفئة")
            reasons.append(f"تغطية {coverage:.1f}% ({q['valid_count']}/{q['eligible_count']} مؤهل)")
            reasons.append(f"تكرار {cnt}/{denom} ({pct:.1f}%)")
            if role == "priority_demand":
                reasons.append("تنبيه: أولوية/طلب — لا يُعامل كدليل نقص")
            elif role == "impact_severity":
                reasons.append("موثّق ضمن دور أثر/شدة (ليس مجرد تكرار)")
            elif role == "barrier":
                reasons.append("عائق مبلّغ عنه — لا يثبت وحده سببية مباشرة")
            if is_small:
                reasons.append(f"عينة صغيرة (<{threshold}) — يُمنع التعميم وكشف الأفراد")

            ref_text = f"{q['header']} | {opt_label}: {cnt}/{denom} ({pct:.1f}%)"
            all_items.append({
                "id": f"{q['key']}::{idx}",
                "col_key": q["key"],
                "col_index": q["col_index"],
                "header": q["header"],
                "col_type": ctype,
                "role": role,
                "role_label": ANALYTICAL_ROLES[role],
                "option": opt_label,
                "count": cnt,
                "denominator": denom,
                "percent": pct,
                "eligible_count": q["eligible_count"],
                "coverage_pct": coverage,
                "missing_count": q["missing_count"],
                "has_condition": q["has_condition"],
                "condition_label": q["condition_label"],
                "is_multi": ctype == "multi",
                "small_sample": is_small,
                "relevance_score": rel_score,
                "matched_keywords": matched_kws,
                "impact_bonus": impact_bonus,
                "ranking_reason": " · ".join(reasons),
                "default_section": _default_section_for_role(role),
                "suggested": False,  # نحدّد أفضل المرشّحين بعد الترتيب داخل كل مجموعة
                "ref_text": sanitize_public_text(ref_text),
            })

    # الترتيب داخل كل مجموعة: ملاءمة ← تغطية ← تكرار ← أثر/شدة موثّقة
    groups: Dict[str, List[Dict[str, Any]]] = {
        "need_gap": [],
        "impact_severity": [],
        "barrier": [],
        "priority_demand": [],
        "context_group": [],
    }
    for it in all_items:
        groups[it["role"]].append(it)

    for role_key, g_items in groups.items():
        g_items.sort(
            key=lambda x: (
                -x["relevance_score"],
                -x["coverage_pct"],
                -x["percent"],
                -x["impact_bonus"],
                -x["count"],
            )
        )
        # اقتراح أبرز العناصر غير الصغيرة تلقائياً للمراجعة (حد معقول لكل مجموعة حتى لا يُحشر كل الاستبيان)
        auto_cap = 3 if role_key in ("need_gap", "impact_severity", "barrier") else 2
        if role_key == "context_group":
            auto_cap = 1
        picked = 0
        for rank_idx, it in enumerate(g_items, start=1):
            it["rank_in_group"] = rank_idx
            if not it["small_sample"] and picked < auto_cap:
                if it["col_type"] != "numeric" or it["id"].endswith("__numeric_mean__"):
                    it["suggested"] = True
                    picked += 1

    # ترتيب جميع العناصر بحسب ترتيب المجموعات
    ordered_roles = ("need_gap", "impact_severity", "barrier", "priority_demand", "context_group")
    flat_ordered: List[Dict[str, Any]] = []
    for rk in ordered_roles:
        flat_ordered.extend(groups[rk])

    has_impact = any(not it["small_sample"] for it in groups["impact_severity"])
    has_barriers = any(not it["small_sample"] for it in groups["barrier"])
    has_needs = any(not it["small_sample"] for it in groups["need_gap"])

    sufficiency = {
        "has_need_gap": has_needs,
        "has_impact_severity": has_impact,
        "has_barrier": has_barriers,
        "impact_message": "" if has_impact else "البيانات ما بتكفي لإثبات أثر أو شدة مقاسة (لا يوجد عمود «أثر أو شدة» بعينة كافية).",
        "barrier_message": "" if has_barriers else "البيانات ما بتكفي لرصد عوائق مبلّغ عنها (لا يوجد عمود «عائق» بعينة كافية).",
        "need_message": "" if has_needs else "لا يوجد عمود مُصنّف كـ«حاجة أو نقص» بعينة كافية في الملف المرفوع.",
        "small_sample_threshold": threshold,
        "role_column_counts": role_counts,
    }
    return flat_ordered, sufficiency


def suggest_evidence(report: Dict[str, Any], payload: Dict[str, Any]) -> Dict[str, Any]:
    context = validate_context(payload)
    items, sufficiency = _build_evidence_items(report, context)
    return {
        "context": context,
        "items": items,
        "sufficiency": sufficiency,
        "questions_count": len(report.get("questions", [])),
        "suggested_count": sum(1 for it in items if it["suggested"]),
    }


def _fmt_ev_inline(items: List[Dict[str, Any]]) -> str:
    parts = []
    for it in items:
        if it.get("is_numeric_summary"):
            if it["small_sample"]:
                parts.append(
                    f"{it['mean_label']} ضمن «{it['header']}» ({it['responded_label']} — عينة صغيرة لا يُعمَّم)"
                )
            else:
                parts.append(
                    f"{it['mean_label']}، و{it['responded_label']} (الوسيط {it['median']}، المدى {it['min']}–{it['max']}) "
                    f"[{it['header']} | {it['mean_label']} | {it['responded_label']}]"
                )
        elif it["small_sample"]:
            parts.append(
                f"«{it['option']}» ضمن «{it['header']}» [عينة صغيرة: {it['count']}/{it['denominator']} — لا يُعمَّم]"
            )
        else:
            multi_note = "، متعدد الاختيارات" if it["is_multi"] else ""
            cond_note = f"، شرطي ({it['condition_label']})" if it["has_condition"] else ""
            parts.append(
                f"«{it['option']}» ({it['count']}/{it['denominator']}، أي {it['percent']:.1f}%{multi_note}{cond_note}) "
                f"[{it['header']} | {it['option']}: {it['count']}/{it['denominator']} ({it['percent']:.1f}%)]"
            )
    return "؛ ".join(parts)


def generate_dynamic_draft(report: Dict[str, Any], payload: Dict[str, Any]) -> Dict[str, Any]:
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

    ev_need = [it for it in selected if it["role"] == "need_gap"]
    ev_impact = [it for it in selected if it["role"] == "impact_severity"]
    ev_barrier = [it for it in selected if it["role"] == "barrier"]
    ev_priority = [it for it in selected if it["role"] == "priority_demand"]
    ev_context = [it for it in selected if it["role"] == "context_group"]
    small_selected = [it for it in selected if it["small_sample"]]

    name = context["initiative_name"]
    govs = context["governorates_display"]
    sector = context["sector"]
    target = context["target_group"]
    team_notes = context["team_notes"]

    # 1) بيان المشكلة = من + أين + ما الفجوة (مع الفصل التام بين ملاحظات الفريق ونتائج الملف المرفوع)
    problem_parts = [
        f"تركّز مبادرة «{name}» في مجال «{sector}» على «{target}» في «{govs}».",
        f"ملاحظة الفريق (سياق مُدخل من الفريق وليس نتيجة استبيان): {team_notes}",
    ]
    if ev_need:
        problem_parts.append(
            f"نتائج مقاسة من الملف المرفوع (أدلة حاجة أو نقص): {_fmt_ev_inline(ev_need)}."
        )
    elif ev_context:
        problem_parts.append(
            f"تتوفر من الملف المرفوع بيانات سياق/فئة فقط: {_fmt_ev_inline(ev_context)}؛ "
            "ولم تُختر أدلة حاجة أو نقص مباشرة لبيان الفجوة."
        )
    else:
        problem_parts.append(
            "لم تُربط أدلة حاجة أو نقص من الملف المرفوع ببيان المشكلة بعد؛ تعتمد الصياغة الحالية على ملاحظات الفريق فقط."
        )
    if ev_priority:
        problem_parts.append(
            f"مؤشرات أولوية/طلب مبلّغ عنها (تُقرأ كاهتمام أو طلب، لا كدليل نقص بحد ذاتها): {_fmt_ev_inline(ev_priority)}."
        )

    # 2) ليش مهمة = على مين أثرها + كيف + ما الأثر المقاس إن وُجد
    importance_parts = [
        f"يرتبط هذا التحدي بالفئة المستهدفة «{target}» ضمن نطاق «{govs}» في مجال «{sector}»."
    ]
    if ev_impact:
        importance_parts.append(
            f"الأثر أو الشدة المقاسة في الملف المرفوع: {_fmt_ev_inline(ev_impact)}."
        )
    else:
        importance_parts.append(
            "البيانات ما بتكفي لإثبات أثر أو شدة مقاسة في الملف المرفوع؛ "
            "لذلك لا يُدَّعى حجم ضرر رقمي، ويبقى تقدير الأهمية رهن توثيق إضافي من الفريق أو مسح ميداني."
        )
    if ev_context and ev_impact:
        importance_parts.append(f"السياق الفئوي المساند: {_fmt_ev_inline(ev_context)}.")

    # 3) العوائق أو العوامل المحتملة = عوائق مبلّغ عنها أو فرضيات منفصلة، لا سببية
    if ev_barrier:
        factors_text = (
            f"عوائق مبلّغ عنها في الملف المرفوع: {_fmt_ev_inline(ev_barrier)}. "
            "ملاحظة منهجية: ظهور هذه العوائق أو تكرارها لا يثبت وحده علاقة سببية مباشرة ولا يحدد شدة كل عائق مقارنةً بغيره؛ "
            "تُعرض بوصفها عوامل مبلّغاً عنها تحتاج إلى مراجعة الفريق عند تصميم الاستجابة."
        )
    else:
        factors_text = (
            "البيانات ما بتكفي لرصد عوائق مبلّغ عنها ضمن الملف المرفوع. "
            "لا تُفترض أسباب من خارج البيانات؛ إن لدى الفريق فرضيات حول العوامل المؤثرة، يمكن إضافتها هنا بوصفها فرضيات منفصلة غير مقاسة بالاستبيان."
        )

    # 4) الهدف والاستجابة المقترحة — حقل يقرره الفريق (بلا ميزانية أو التزام زمني أو نشاط مخترع)
    response_text = (
        f"[يُقرّره الفريق] تحديد الهدف الرئيسي والأنشطة المناسبة لمبادرة «{name}» في مجال «{sector}» بما يلائم «{target}» في «{govs}»."
    )

    # 5) مؤشر نجاح مقترح — حقل يقرره الفريق (بلا قيم مستهدفة مخترعة)
    indicator_text = (
        "[يُقرّره الفريق] صياغة مؤشر نجاح قابل للقياس ومصدر التحقق منه، مع تحديد القيمة المستهدفة والإطار الزمني بعد موافقة الفريق."
    )

    sections = {
        "problem": "\n".join(problem_parts),
        "importance": "\n".join(importance_parts),
        "factors": factors_text,
        "response": response_text,
        "indicator": indicator_text,
    }

    warnings: List[str] = [
        f"مصدر الأرقام: {SOURCE_DISPLAY}. رفع الملف لا يعني التحقق الميداني منه.",
    ]
    if not sufficiency["has_impact_severity"]:
        warnings.append(sufficiency["impact_message"])
    if not sufficiency["has_barrier"]:
        warnings.append(sufficiency["barrier_message"])
    if small_selected:
        warnings.append(
            f"تتضمن الأدلة المختارة {len(small_selected)} بنداً بعينة صغيرة (<{sufficiency['small_sample_threshold']} ردود)؛ يُمنع التعميم منها أو كشف أفراد."
        )
    if any(it["is_multi"] for it in selected):
        warnings.append("بعض الأدلة من أسئلة متعددة الاختيارات: يُحسب كل خيار مرة للرد وقد يتجاوز مجموع النسب 100%.")
    if report.get("summary", {}).get("duplicate_id_groups"):
        dup_n = report["summary"]["duplicate_id_groups"]
        warnings.append(f"تنبيه: يوجد {dup_n} معرّف مكرّر في الملف المرفوع؛ النتائج تشمل جميع الصفوف ولم يُحذف أي رد.")
    elif not report.get("summary", {}).get("has_reliable_id"):
        warnings.append("تنبيه: لا يوجد عمود معرّف موثوق في الملف المرفوع؛ لم يتم التحقق من تكرار الردود.")

    return {
        "context": context,
        "sections": sections,
        "references": selected,
        "sufficiency": sufficiency,
        "warnings": warnings,
    }
