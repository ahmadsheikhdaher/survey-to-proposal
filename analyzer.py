# -*- coding: utf-8 -*-
"""
محرك التحليل العام (Dynamic Analyzer) لأي استبيان Excel بعد تأكيد المستخدم لإعداد الأعمدة.
- لا يفترض أسئلة أو خيارات أو أوراقاً أو فواصل ثابتة.
- يفصل بين المؤهلين (eligible) والصالح (valid) والمفقود (missing) وغير المنطبق (not_applicable).
- لا يحسب الفراغ كـ«لا»، ولا يحذف الردود المكررة بصمت.
- يحجب الأعمدة الشخصية/التواصل من التحليل والتصديرات الافتراضية.
"""

from __future__ import annotations

import re
import statistics
from collections import Counter
from typing import Any, Dict, List, Optional, Set, Tuple

from schema_detector import (
    ANALYTICAL_ROLES,
    COLUMN_TYPES,
    clean_cell,
    normalize_match,
)
from xlsx_reader import XlsxReadError, read_xlsx_sheet

SMALL_SAMPLE_THRESHOLD = 5
ARABIC_DIGITS_MAP = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


class SurveyAnalysisError(Exception):
    """خطأ واضح بالعربية عند وجود خلل في الملف أو إعداد الأعمدة."""


def _parse_numeric(text: str) -> Optional[float]:
    cleaned = clean_cell(text).translate(ARABIC_DIGITS_MAP)
    if not cleaned:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def _split_multi(raw_text: str, delimiter: str) -> List[str]:
    """تقسيم إجابات السؤال متعدد الاختيارات باستخدام الفاصل الذي أكّده المستخدم فقط."""
    if raw_text is None:
        return []
    text = str(raw_text)
    if not clean_cell(text):
        return []
    if not delimiter:
        val = clean_cell(text)
        return [val] if val else []

    if delimiter == ";؛":
        parts = re.split(r"[;؛]+", text)
    elif delimiter == "\n" or delimiter == "\\n":
        parts = re.split(r"[\r\n]+", text)
    else:
        parts = text.split(delimiter)

    # تنظيف وإزالة التكرار داخل نفس الرد مع الحفاظ على الترتيب (كل خيار يُحسب مرة واحدة لكل رد)
    cleaned_parts = [clean_cell(p) for p in parts]
    cleaned_parts = [p for p in cleaned_parts if p]
    return list(dict.fromkeys(cleaned_parts))


def _round_pct(count: int, denom: int) -> float:
    if denom <= 0:
        return 0.0
    return round((count / denom) * 100.0, 1)


def _match_condition(parent_val: str, expected_val: str, parent_type: str, parent_delim: str) -> bool:
    norm_exp = normalize_match(expected_val)
    if not norm_exp:
        return True
    if not clean_cell(parent_val):
        return False
    if parent_type == "multi":
        items = _split_multi(parent_val, parent_delim)
        return any(normalize_match(it) == norm_exp for it in items)
    return normalize_match(parent_val) == norm_exp


def _cluster_open_text(
    valid_entries: List[str],
    declared_clusters: Dict[str, List[str]],
) -> Tuple[List[Dict[str, Any]], int]:
    """
    تجميع شفاف للنص الحر باستخدام مفردات معلنة فقط (دون استنتاج آلي أو اقتباسات خام).
    كل رد يُحسب مرة واحدة لكل مجموعة مطابقة.
    """
    if not declared_clusters:
        return [], len(valid_entries)

    counts: Counter[str] = Counter()
    unmatched = 0
    for txt in valid_entries:
        norm_txt = normalize_match(txt)
        matched_any = False
        for group_label, keywords in declared_clusters.items():
            clean_kws = [normalize_match(kw) for kw in keywords if normalize_match(kw)]
            if any(kw in norm_txt for kw in clean_kws):
                counts[group_label] += 1
                matched_any = True
        if not matched_any:
            unmatched += 1

    denom = len(valid_entries)
    rows: List[Dict[str, Any]] = []
    for group_label, keywords in declared_clusters.items():
        cnt = counts.get(group_label, 0)
        rows.append({
            "label": group_label,
            "count": cnt,
            "percent": _round_pct(cnt, denom),
            "keywords": [k for k in keywords if clean_cell(k)],
            "small_sample": 0 < cnt < SMALL_SAMPLE_THRESHOLD,
            "is_cluster": True,
        })
    if unmatched > 0:
        rows.append({
            "label": "أخرى / غير مصنّفة ضمن المفردات المعلنة",
            "count": unmatched,
            "percent": _round_pct(unmatched, denom),
            "keywords": [],
            "small_sample": 0 < unmatched < SMALL_SAMPLE_THRESHOLD,
            "is_cluster": True,
            "is_unmatched": True,
        })
    rows.sort(key=lambda r: (-r["count"], r.get("is_unmatched", False)))
    return rows, unmatched


def _parse_clusters_config(raw_clusters: Any) -> Dict[str, List[str]]:
    """
    تحويل تجميعات النص الحر القادمة من المستخدم:
    إما قاموس {اسم_المجموعة: [كلمة1, كلمة2]} أو نص متعدد الأسطر بصيغة: المجموعة: كلمة1، كلمة2
    """
    if isinstance(raw_clusters, dict):
        return {
            clean_cell(k): [clean_cell(w) for w in v if clean_cell(w)]
            for k, v in raw_clusters.items()
            if clean_cell(k)
        }
    if isinstance(raw_clusters, str):
        out: Dict[str, List[str]] = {}
        for line in raw_clusters.splitlines():
            line = clean_cell(line)
            if not line or ":" not in line:
                continue
            label, rhs = line.split(":", 1)
            label = clean_cell(label)
            kws = [clean_cell(w) for w in re.split(r"[,،;؛]+", rhs) if clean_cell(w)]
            if label and kws:
                out[label] = kws
        return out
    return {}


def analyze_with_schema(
    source: bytes,
    filename: str,
    config: Dict[str, Any],
) -> Dict[str, Any]:
    """
    تحليل أي ملف Excel استناداً إلى الإعداد الذي أكّده المستخدم:
    - sheet_name: اسم الورقة المختارة
    - header_row: رقم صف العناوين (1-based)
    - columns: قائمة إعداد كل عمود (col_index, header, col_type, role, delimiter, condition_col_index, condition_value, text_clusters)
    """
    sheet_name = str(config.get("sheet_name") or "").strip()
    try:
        header_row = int(config.get("header_row") or 1)
    except (ValueError, TypeError) as exc:
        raise SurveyAnalysisError("رقم صف العناوين غير صالح.") from exc

    raw_columns = config.get("columns") or []
    if not raw_columns:
        raise SurveyAnalysisError("لم يتم تمرير أي أعمدة للتحليل. أكّد إعداد الأعمدة أولاً.")

    try:
        rows, available_sheets, actual_sheet = read_xlsx_sheet(source, sheet_name or None)
    except XlsxReadError as exc:
        raise SurveyAnalysisError(str(exc)) from exc

    if header_row not in rows:
        raise SurveyAnalysisError(f"صف العناوين ({header_row}) غير موجود في ورقة «{actual_sheet}».")

    # تنظيف وتجهيز خريطة الأعمدة المعتمدة
    col_defs: List[Dict[str, Any]] = []
    col_defs_by_idx: Dict[int, Dict[str, Any]] = {}
    id_col_def: Optional[Dict[str, Any]] = None
    personal_cols: List[str] = []

    for c in raw_columns:
        try:
            ci = int(c["col_index"])
        except (KeyError, ValueError, TypeError):
            continue
        col_type = str(c.get("col_type") or "skip")
        if col_type not in COLUMN_TYPES:
            col_type = "skip"
        role = str(c.get("role") or "skip")
        if role not in ANALYTICAL_ROLES:
            role = "skip"

        # إذا صُنّف كبيانات شخصية يُستبعد إجبارياً من التحليل والتصدير
        if col_type == "personal" or role == "personal":
            col_type = "personal"
            role = "personal"
        elif col_type == "id":
            role = "id"
        elif col_type == "skip":
            role = "skip"

        header = clean_cell(rows[header_row].get(ci, "")) or clean_cell(c.get("header", "")) or f"عمود {ci + 1}"
        cond_col_raw = c.get("condition_col_index")
        cond_col = None
        if cond_col_raw not in (None, "", -1, "-1"):
            try:
                cond_col = int(cond_col_raw)
            except (ValueError, TypeError):
                cond_col = None

        cdef = {
            "col_index": ci,
            "key": f"c{ci}",
            "header": header,
            "col_type": col_type,
            "role": role,
            "delimiter": str(c.get("delimiter") if c.get("delimiter") is not None else ""),
            "condition_col_index": cond_col,
            "condition_value": clean_cell(c.get("condition_value", "")),
            "text_clusters": _parse_clusters_config(c.get("text_clusters")),
        }
        col_defs.append(cdef)
        col_defs_by_idx[ci] = cdef
        if col_type == "id" and id_col_def is None:
            id_col_def = cdef
        if col_type == "personal":
            personal_cols.append(header)

    # صفوف البيانات الفعلية (بعد صف العناوين مع استبعاد الصفوف الفارغة بالكامل فقط)
    active_col_indices = [c["col_index"] for c in col_defs if c["col_type"] != "skip"]
    data_row_nums = sorted(r for r in rows.keys() if r > header_row)
    effective_rows: List[int] = []
    for rnum in data_row_nums:
        rm = rows[rnum]
        if any(clean_cell(rm.get(ci, "")) for ci in active_col_indices):
            effective_rows.append(rnum)

    total_responses = len(effective_rows)

    # كشف المعرّفات المكررة فقط إذا أكّد المستخدم وجود عمود معرّف موثوق
    has_reliable_id = id_col_def is not None
    id_counts: Counter[str] = Counter()
    row_id_presence: Dict[int, bool] = {}
    row_id_is_dup: Dict[int, bool] = {}
    missing_id_rows = 0

    if has_reliable_id and id_col_def is not None:
        ci_id = id_col_def["col_index"]
        raw_ids: Dict[int, str] = {}
        for rnum in effective_rows:
            rid = clean_cell(rows[rnum].get(ci_id, ""))
            raw_ids[rnum] = rid
            if rid:
                id_counts[rid] += 1
                row_id_presence[rnum] = True
            else:
                missing_id_rows += 1
                row_id_presence[rnum] = False
        duplicate_id_values = {rid: cnt for rid, cnt in id_counts.items() if cnt > 1}
        for rnum, rid in raw_ids.items():
            row_id_is_dup[rnum] = bool(rid and rid in duplicate_id_values)
        duplicate_id_groups = len(duplicate_id_values)
        duplicate_extra_rows = sum(cnt - 1 for cnt in duplicate_id_values.values())
        duplicate_affected_rows = sum(duplicate_id_values.values())
    else:
        duplicate_id_groups = None
        duplicate_extra_rows = None
        duplicate_affected_rows = None

    # الأعمدة التحليلية (نستبعد المعرّفات والبيانات الشخصية والمتجاهلة من الرسوم والنتائج)
    analytical_cols = [
        c for c in col_defs
        if c["col_type"] not in ("id", "personal", "skip") and c["role"] != "skip"
    ]

    # بناء صفوف الردود الآمنة (بدون أعمدة شخصية أو تواصل، وبمعرّف داخلي متسلسل آمن)
    safe_records: List[Dict[str, Any]] = []
    for seq_idx, rnum in enumerate(effective_rows, start=1):
        rm = rows[rnum]
        rec_vals: Dict[str, str] = {}
        for cdef in analytical_cols:
            ci = cdef["col_index"]
            raw_v = rm.get(ci, "")
            if cdef["col_type"] == "multi":
                items = _split_multi(raw_v, cdef["delimiter"])
                rec_vals[cdef["key"]] = "؛ ".join(items) if items else ""
            elif cdef["col_type"] == "open":
                # لحماية الخصوصية في عرض الردود، نقنّع أي بريد أو رقم هاتف محتمل داخل نص حر
                cleaned_txt = clean_cell(raw_v)
                cleaned_txt = re.sub(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}", "[بريد محجوب]", cleaned_txt)
                cleaned_txt = re.sub(r"(?:\+?963|00963|09)\d{7,10}", "[رقم محجوب]", cleaned_txt)
                rec_vals[cdef["key"]] = cleaned_txt
            else:
                rec_vals[cdef["key"]] = clean_cell(raw_v)

        safe_records.append({
            "seq_id": f"R-{seq_idx:03d}",
            "row_num": rnum,
            "is_duplicate": bool(row_id_is_dup.get(rnum, False)) if has_reliable_id else False,
            "missing_id": (not row_id_presence.get(rnum, True)) if has_reliable_id else False,
            "values": rec_vals,
        })

    # حساب النتائج التفصيلية لكل عمود تحليلي
    questions_out: List[Dict[str, Any]] = []
    calc_alerts: List[str] = []

    if not has_reliable_id:
        calc_alerts.append(
            "لم يُحدَّد عمود معرّف موثوق في هذا الملف؛ لذلك لا يمكن كشف الردود المكررة ولن يُدَّعى عدم وجود تكرار."
        )
    elif duplicate_id_groups and duplicate_id_groups > 0:
        calc_alerts.append(
            f"رُصد {duplicate_id_groups} معرّف مكرّر (إجمالي {duplicate_affected_rows} صفاً، منها {duplicate_extra_rows} صفاً إضافياً). "
            "لم يُحذف أي رد بصمت؛ تُحسب النتائج على جميع الصفوف الموجودة حتى يقرر الفريق المعالجة."
        )
    if missing_id_rows > 0:
        calc_alerts.append(f"يوجد {missing_id_rows} صف بلا معرّف رد في عمود المعرّف المحدد.")

    for cdef in analytical_cols:
        ci = cdef["col_index"]
        ctype = cdef["col_type"]
        role = cdef["role"]
        cond_ci = cdef["condition_col_index"]
        cond_val = cdef["condition_value"]
        has_condition = cond_ci is not None and cond_ci in col_defs_by_idx and bool(cond_val)
        parent_def = col_defs_by_idx[cond_ci] if has_condition else None

        eligible_count = 0
        not_applicable_count = 0
        valid_count = 0
        missing_count = 0
        invalid_numeric_count = 0
        counter: Counter[str] = Counter()
        numeric_vals: List[float] = []
        open_texts: List[str] = []
        cond_mismatch_filled = 0

        for rnum in effective_rows:
            rm = rows[rnum]
            raw_v = rm.get(ci, "")
            cleaned_v = clean_cell(raw_v)

            is_eligible = True
            if has_condition and parent_def is not None:
                p_raw = rm.get(parent_def["col_index"], "")
                is_eligible = _match_condition(
                    p_raw,
                    cond_val,
                    parent_def["col_type"],
                    parent_def["delimiter"],
                )
                if not is_eligible:
                    not_applicable_count += 1
                    if cleaned_v:
                        cond_mismatch_filled += 1
                    continue

            eligible_count += 1
            if not cleaned_v:
                missing_count += 1
                continue

            if ctype == "single":
                valid_count += 1
                counter[cleaned_v] += 1
            elif ctype == "multi":
                items = _split_multi(raw_v, cdef["delimiter"])
                if items:
                    valid_count += 1
                    for it in items:
                        counter[it] += 1
                else:
                    missing_count += 1
            elif ctype == "numeric":
                num = _parse_numeric(cleaned_v)
                if num is None:
                    invalid_numeric_count += 1
                else:
                    valid_count += 1
                    numeric_vals.append(num)
                    label = str(int(num)) if num.is_integer() else str(round(num, 2))
                    counter[label] += 1
            elif ctype == "open":
                valid_count += 1
                open_texts.append(cleaned_v)

        coverage_pct = _round_pct(valid_count, eligible_count)
        rows_out: List[Dict[str, Any]] = []
        extra: Dict[str, Any] = {}
        note = ""
        small_sample_flag = 0 < valid_count < SMALL_SAMPLE_THRESHOLD

        if ctype in ("single", "multi"):
            for label, cnt in counter.most_common():
                rows_out.append({
                    "label": label,
                    "count": cnt,
                    "percent": _round_pct(cnt, valid_count),
                    "small_sample": 0 < cnt < SMALL_SAMPLE_THRESHOLD,
                })
            if ctype == "multi":
                pct_sum = round(sum(r["percent"] for r in rows_out), 1)
                extra["percent_sum"] = pct_sum
                extra["total_selections"] = sum(r["count"] for r in rows_out)
                shown_delim = "سطر جديد" if cdef["delimiter"] in ("\n", "\\n") else (cdef["delimiter"] or "بدون فاصل")
                note = f"سؤال متعدد الاختيارات (الفاصل المؤكّد: {shown_delim}). يُحسب كل خيار مرة واحدة للرد؛ قد يتجاوز مجموع النسب 100%."
        elif ctype == "numeric":
            def _sort_key(item: Tuple[str, int]) -> float:
                try:
                    return float(item[0])
                except ValueError:
                    return 0.0
            for label, cnt in sorted(counter.items(), key=_sort_key):
                rows_out.append({
                    "label": label,
                    "count": cnt,
                    "percent": _round_pct(cnt, valid_count),
                    "small_sample": 0 < cnt < SMALL_SAMPLE_THRESHOLD,
                })
            if numeric_vals:
                extra["mean"] = round(sum(numeric_vals) / len(numeric_vals), 2)
                extra["median"] = round(float(statistics.median(numeric_vals)), 2)
                extra["min"] = round(min(numeric_vals), 2)
                extra["max"] = round(max(numeric_vals), 2)
                # استنتاج سقف المقياس للعرض الوصفي فقط دون تغيير أي حساب
                m_scale = re.search(r"(\d+)\s*[-–إلى]\s*(\d+)", clean_cell(cdef["header"]).translate(ARABIC_DIGITS_MAP))
                if m_scale:
                    hi = max(int(m_scale.group(1)), int(m_scale.group(2)))
                    extra["scale_max"] = hi
                elif extra["min"] >= 0 and extra["max"] <= 5:
                    extra["scale_max"] = 5
                elif extra["min"] >= 0 and extra["max"] <= 10:
                    extra["scale_max"] = 10
                else:
                    extra["scale_max"] = None
            if invalid_numeric_count > 0:
                note = f"وُجدت {invalid_numeric_count} قيمة غير رقمية مستبعدة من الإحصاء العددي."
                calc_alerts.append(f"العمود «{cdef['header']}» يحتوي على {invalid_numeric_count} قيمة غير رقمية لم تُحتسب في المتوسط/التوزيع.")
        elif ctype == "open":
            clusters, unmatched = _cluster_open_text(open_texts, cdef["text_clusters"])
            rows_out = clusters
            extra["clusters_declared"] = bool(cdef["text_clusters"])
            extra["unmatched_count"] = unmatched
            extra["declared_clusters"] = cdef["text_clusters"]
            if cdef["text_clusters"]:
                note = "تجميعات نص حر بناءً على المفردات المعلنة التي أدخلها المستخدم فقط (من دون اقتباسات خام أو استنتاج آلي)."
            else:
                note = "عمود نص حر: لم تُعرَّف مفردات تجميع بعد؛ لا تُعرض اقتباسات خام تلقائياً حفاظاً على الخصوصية."

        if has_condition and parent_def is not None:
            cond_note = f"سؤال شرطي: يُحسب فقط عندما «{parent_def['header']}» = «{cond_val}»."
            note = f"{cond_note} {note}".strip()
            if cond_mismatch_filled > 0:
                calc_alerts.append(
                    f"العمود الشرطي «{cdef['header']}»: رُصدت {cond_mismatch_filled} إجابة مكتوبة رغم عدم تحقق الشرط (لم تُحتسب ضمن المؤهلين)."
                )

        if missing_count > 0 and eligible_count > 0 and (missing_count / eligible_count) >= 0.25:
            calc_alerts.append(
                f"العمود «{cdef['header']}» فيه {missing_count} قيمة مفقودة من أصل {eligible_count} مؤهل (لا تُحسب كـ«لا»)."
            )

        questions_out.append({
            "col_index": ci,
            "key": cdef["key"],
            "header": cdef["header"],
            "col_type": ctype,
            "col_type_label": COLUMN_TYPES.get(ctype, ctype),
            "role": role,
            "role_label": ANALYTICAL_ROLES.get(role, role),
            "delimiter": cdef["delimiter"],
            "has_condition": has_condition,
            "condition_label": (
                f"«{parent_def['header']}» = «{cond_val}»" if has_condition and parent_def is not None else ""
            ),
            "eligible_count": eligible_count,
            "not_applicable_count": not_applicable_count,
            "valid_count": valid_count,
            "missing_count": missing_count,
            "invalid_numeric_count": invalid_numeric_count,
            "coverage_pct": coverage_pct,
            "denominator": valid_count,
            "denominator_label": (
                f"{valid_count} إجابة صالحة من أصل {eligible_count} مؤهل"
                + (f" ({not_applicable_count} غير مؤهل)" if has_condition else "")
            ),
            "small_sample": small_sample_flag,
            "note": note,
            "rows": rows_out,
            "extra": extra,
        })

    # ملخص الأدوار التحليلية لإظهار تنبيهات نقص البيانات مبكراً
    roles_present = Counter(q["role"] for q in questions_out if q["valid_count"] > 0)
    if roles_present.get("impact_severity", 0) == 0:
        calc_alerts.append("لا يوجد عمود مُصنّف كـ«أثر أو شدة» ببيانات صالحة: البيانات ما بتكفي لاستنتاج شدة أو أثر مقاس.")
    if roles_present.get("barrier", 0) == 0:
        calc_alerts.append("لا يوجد عمود مُصنّف كـ«عائق» ببيانات صالحة: البيانات ما بتكفي لتحديد عوائق مبلّغ عنها.")

    return {
        "meta": {
            "filename": filename,
            "sheet_name": actual_sheet,
            "header_row": header_row,
            "available_sheets": available_sheets,
            "source_label": "الملف المرفوع",
            "small_sample_threshold": SMALL_SAMPLE_THRESHOLD,
            "excluded_personal_columns": personal_cols,
            "id_column_header": id_col_def["header"] if id_col_def else "",
        },
        "summary": {
            "total_responses": total_responses,
            "has_reliable_id": has_reliable_id,
            "duplicate_id_groups": duplicate_id_groups,
            "duplicate_extra_rows": duplicate_extra_rows,
            "duplicate_affected_rows": duplicate_affected_rows,
            "missing_id_rows": missing_id_rows,
        },
        "alerts": calc_alerts,
        "analytical_columns": [
            {"key": c["key"], "header": c["header"], "col_type": c["col_type"], "role": c["role"]}
            for c in analytical_cols
        ],
        "questions": questions_out,
        "records": safe_records,
        "config_used": {
            "sheet_name": actual_sheet,
            "header_row": header_row,
            "columns": col_defs,
        },
    }
