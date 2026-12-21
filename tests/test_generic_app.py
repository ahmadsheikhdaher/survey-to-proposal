# -*- coding: utf-8 -*-
"""
اختبارات شاملة للنسخة العامة من «من الاستبيان لمقترح التمويل».
تستخدم بيانات اصطناعية فقط داخل هذا الملف (لا توجد أي بيانات حقيقية أو عيّنات مرفقة).
"""

from __future__ import annotations

import csv
import io
import json
import re
import sys
import tempfile
import threading
import unittest
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import List, Tuple
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from analyzer import analyze_with_schema
from app import STATE, create_server
from evidence_engine import generate_dynamic_draft, suggest_evidence
from exporter import (
    export_draft_docx,
    export_draft_markdown,
    export_draft_pdf,
    export_draft_pptx,
    export_draft_txt,
    export_draft_xlsx,
    export_responses_csv,
    export_responses_json,
    export_responses_markdown,
    export_responses_xlsx,
)
from pdf_writer import find_local_browser
from schema_detector import inspect_workbook
from xlsx_reader import index_to_col_letters, read_xlsx_sheet


def _make_synth_xlsx(sheet_name: str, header_row: int, headers: List[str], rows: List[List[str]]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            "</Types>",
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<sheets><sheet name="{escape(sheet_name)}" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>",
        )
        row_xmls: List[str] = []
        if header_row > 1:
            row_xmls.append(f'<row r="1"><c r="A1" t="inlineStr"><is><t>مذكرة أعلى الجدول</t></is></c></row>')

        def _row(rnum: int, vals: List[str]) -> str:
            cells = []
            for ci, v in enumerate(vals):
                if v == "":
                    continue
                ref = f"{index_to_col_letters(ci)}{rnum}"
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{escape(v)}</t></is></c>')
            return f'<row r="{rnum}">{"".join(cells)}</row>'

        row_xmls.append(_row(header_row, headers))
        for off, r in enumerate(rows, start=1):
            row_xmls.append(_row(header_row + off, r))

        zf.writestr(
            "xl/worksheets/sheet1.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheetData>{"".join(row_xmls)}</sheetData></worksheet>',
        )
    return buf.getvalue()


def _build_file_a() -> bytes:
    """ملف اصطناعي أ: ورقة مخصصة، صف عناوين 3، شرطي، متعدد، مفقود، معرّف مكرّر، وبيانات شخصية."""
    headers = [
        "معرّف_السجل",
        "الاسم الكامل",
        "رقم الهاتف",
        "البريد الإلكتروني",
        "الفئة العمرية",
        "هل تواجه نقصاً في الأدوات التدريبية؟",
        "ما نوع النقص في الأدوات؟",
        "مستوى شدة الأثر (1-5)",
        "ما هي العوائق الرئيسية؟",
        "ما الدورات التي تفضلها؟",
        "ملاحظات إضافية",
    ]
    rows = [
        ["T-01", "شخص اختبار أول", "0900001111", "a1@test.invalid", "18-24", "نعم", "أجهزة حاسوب | إنترنت | أجهزة حاسوب", "5", "كلفة عالية; بعد المسافة", "برمجة؛ تصميم", "نحتاج أجهزة وصيانة"],
        ["T-02", "شخص اختبار ثاني", "0900002222", "a2@test.invalid", "18-24", "نعم", "إنترنت | كهرباء", "4", "كلفة عالية; ضيق الوقت", "برمجة؛ بيانات", "سعر النقل غالي"],
        ["T-02", "شخص اختبار ثالث", "0900003333", "a3@test.invalid", "25-34", "نعم", "أجهزة حاسوب", "5", "بعد المسافة", "بيانات", "=SUM(1+1)"],
        ["T-03", "شخص اختبار رابع", "0900004444", "a4@test.invalid", "25-34", "نعم", "", "4", "كلفة عالية", "تصميم", "تكلفة الدورات عالية"],
        ["T-04", "شخص اختبار خامس", "0900005555", "a5@test.invalid", "18-24", "لا", "", "2", "ضيق الوقت", "برمجة", ""],
        ["T-05", "شخص اختبار سادس", "0900006666", "a6@test.invalid", "25-34", "لا", "نص خاطئ رغم لا", "3", "ضيق الوقت", "تصميم", "لا يوجد"],
        ["T-06", "شخص اختبار سابع", "0900007777", "a7@test.invalid", "18-24", "نعم", "أجهزة حاسوب | كهرباء", "5", "كلفة عالية", "برمجة", "ضعف كهرباء"],
        ["T-07", "شخص اختبار ثامن", "0900008888", "a8@test.invalid", "18-24", "نعم", "أجهزة حاسوب | إنترنت", "4", "كلفة عالية", "برمجة", ""],
        ["T-08", "شخص اختبار تاسع", "0900009999", "a9@test.invalid", "25-34", "", "", "3", "بعد المسافة", "بيانات", ""],
        ["T-09", "شخص اختبار عاشر", "0900010000", "a10@test.invalid", "25-34", "لا", "", "2", "ضيق الوقت", "تصميم", ""],
    ]
    return _make_synth_xlsx("بيانات_ورشة", 3, headers, rows)


def _build_file_b() -> bytes:
    """ملف اصطناعي ب: صف عناوين 1، دون معرّف، دون مؤشرات أثر أو عوائق، ومع عينة صغيرة (<5)."""
    headers = [
        "المنطقة السكنية",
        "هل ترغب بحضور نشاط ثقافي؟",
    ]
    rows = [
        ["حي أ", "نعم"],
        ["حي أ", "نعم"],
        ["حي أ", "نعم"],
        ["حي أ", "لا"],
        ["حي أ", "نعم"],
        ["حي ب", "نعم"],
        ["حي ب", ""],
    ]
    return _make_synth_xlsx("استطلاع_ميداني", 1, headers, rows)


def _read_zip_all_xml_text(raw: bytes) -> str:
    buf = io.BytesIO(raw)
    texts: List[str] = []
    with zipfile.ZipFile(buf, "r") as zf:
        for name in zf.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                data = zf.read(name).decode("utf-8", errors="ignore")
                ET.fromstring(data)  # التأكد من صحة بنية XML
                texts.append(data)
    return "\n".join(texts)


class TestGenericSurveyApp(unittest.TestCase):
    def test_no_old_hardcoded_artifacts_in_source(self) -> None:
        forbidden = ("8.xlsx", "بُناة الغد", "دوما")
        checked_files = [
            ROOT / "app.py",
            ROOT / "analyzer.py",
            ROOT / "schema_detector.py",
            ROOT / "evidence_engine.py",
            ROOT / "exporter.py",
            ROOT / "ooxml_writers.py",
            ROOT / "pdf_writer.py",
            ROOT / "README.md",
            ROOT / "static" / "index.html",
            ROOT / "static" / "app.js",
            ROOT / "static" / "styles.css",
        ]
        for f in checked_files:
            txt = f.read_text(encoding="utf-8")
            for term in forbidden:
                self.assertNotIn(term, txt, f"وجدت إشارة قديمة '{term}' في {f.name}")
        self.assertFalse((ROOT / "sample_data").exists())

    def test_file_a_analysis_independent_math_and_all_10_exports(self) -> None:
        file_a = _build_file_a()
        prev = inspect_workbook(file_a, "synth_a.xlsx")
        self.assertEqual(prev["selected_sheet"], "بيانات_ورشة")
        self.assertEqual(prev["selected_header_row"], 3)
        self.assertEqual(prev["estimated_data_rows"], 10)

        # تأكيد الإعداد الديناميكي للأعمدة
        config = {
            "sheet_name": "بيانات_ورشة",
            "header_row": 3,
            "columns": [
                {"col_index": 0, "col_type": "id", "role": "id"},
                {"col_index": 1, "col_type": "personal", "role": "personal"},
                {"col_index": 2, "col_type": "personal", "role": "personal"},
                {"col_index": 3, "col_type": "personal", "role": "personal"},
                {"col_index": 4, "col_type": "single", "role": "context_group"},
                {"col_index": 5, "col_type": "single", "role": "need_gap"},
                {"col_index": 6, "col_type": "multi", "role": "need_gap", "delimiter": "|", "condition_col_index": 5, "condition_value": "نعم"},
                {"col_index": 7, "col_type": "numeric", "role": "impact_severity"},
                {"col_index": 8, "col_type": "multi", "role": "barrier", "delimiter": ";"},
                {"col_index": 9, "col_type": "multi", "role": "priority_demand", "delimiter": "؛"},
                {"col_index": 10, "col_type": "open", "role": "barrier", "text_clusters": "كلفة ومواصلات: سعر، غالي، تكلفة\nكهرباء وتجهيزات: أجهزة، كهرباء"},
            ],
        }
        report = analyze_with_schema(file_a, "synth_a.xlsx", config)

        # حساب مستقل للتحقق
        self.assertEqual(report["summary"]["total_responses"], 10)
        self.assertTrue(report["summary"]["has_reliable_id"])
        self.assertEqual(report["summary"]["duplicate_id_groups"], 1)  # T-02 مكرر
        self.assertEqual(report["summary"]["duplicate_affected_rows"], 2)

        q_need = next(q for q in report["questions"] if q["col_index"] == 5)
        self.assertEqual(q_need["eligible_count"], 10)
        self.assertEqual(q_need["valid_count"], 9)
        self.assertEqual(q_need["missing_count"], 1)  # الفراغ لم يُحسب كـ «لا»
        yes_row = next(r for r in q_need["rows"] if r["label"] == "نعم")
        no_row = next(r for r in q_need["rows"] if r["label"] == "لا")
        self.assertEqual((yes_row["count"], yes_row["percent"]), (6, 66.7))
        self.assertEqual((no_row["count"], no_row["percent"]), (3, 33.3))

        # التحقق من السؤال الشرطي متعدد الاختيارات (6 مؤهلين، 5 صالح، 1 مفقود، 4 غير مؤهل، مع إزالة تكرار أجهزة حاسوب داخل T-01)
        q_cond = next(q for q in report["questions"] if q["col_index"] == 6)
        self.assertEqual((q_cond["eligible_count"], q_cond["valid_count"], q_cond["missing_count"], q_cond["not_applicable_count"]), (6, 5, 1, 4))
        pc_row = next(r for r in q_cond["rows"] if r["label"] == "أجهزة حاسوب")
        self.assertEqual((pc_row["count"], pc_row["percent"]), (4, 80.0))  # 4/5

        # شدة الأثر الرقمي: [5,4,5,4,2,3,5,4,3,2] -> mean = 3.7, median = 4.0
        q_imp = next(q for q in report["questions"] if q["col_index"] == 7)
        self.assertEqual(q_imp["extra"]["mean"], 3.7)
        self.assertEqual(q_imp["extra"]["median"], 4.0)

        # العوائق: كلفة عالية 5/10 = 50.0%
        q_bar = next(q for q in report["questions"] if q["col_index"] == 8)
        cost_row = next(r for r in q_bar["rows"] if r["label"] == "كلفة عالية")
        self.assertEqual((cost_row["count"], cost_row["percent"]), (5, 50.0))

        # تصديرات الردود الـ4 (دون أسماء أو معرّفات أو هواتف أو إيميلات + حماية من حقن الصيغ)
        sensitive_tokens = ("T-01", "T-02", "شخص اختبار", "090000", "test.invalid")
        r_xlsx = export_responses_xlsx(report)
        r_csv = export_responses_csv(report)
        r_md = export_responses_markdown(report)
        r_json = export_responses_json(report)

        self.assertTrue(r_csv.startswith(b"\xef\xbb\xbf"))
        self.assertIn("'=SUM(1+1)", r_csv.decode("utf-8-sig"))
        for label, txt in [
            ("resp_xlsx", _read_zip_all_xml_text(r_xlsx)),
            ("resp_csv", r_csv.decode("utf-8-sig")),
            ("resp_md", r_md.decode("utf-8")),
            ("resp_json", r_json.decode("utf-8")),
        ]:
            for tok in sensitive_tokens:
                self.assertNotIn(tok, txt, f"تسريب بيانات حساسة ({tok}) في {label}")
        r_xlsx_xml = _read_zip_all_xml_text(r_xlsx)
        self.assertIn("&apos;=SUM(1+1)", r_xlsx_xml)
        # قراءة الملف الناتج بقارئ Excel للتأكد من صحة فتحه وعدم تنفيذ الصيغة
        parsed_rows, _, _ = read_xlsx_sheet(r_xlsx)
        self.assertIn("'=SUM(1+1)", [v for rm in parsed_rows.values() for v in rm.values()])

        # محرّك الأدلة وتوليد المسودة
        ctx_payload = {
            "initiative_name": "مبادرة اختبار آلي",
            "governorates": ["حمص", "أخرى / غير محددة"],
            "governorate_other": "ريف شمالي",
            "sector": "التكنولوجيا والتحول الرقمي",
            "target_group": "شباب وطلاب",
            "team_notes": "وصف الفريق حاجة لمسارات تدريبية عملية.",
            "donor_instructions": "",
        }
        sug = suggest_evidence(report, ctx_payload)
        self.assertTrue(sug["sufficiency"]["has_impact_severity"])
        self.assertTrue(sug["sufficiency"]["has_barrier"])
        picked = [{"id": it["id"], "section": it["default_section"]} for it in sug["items"] if it["suggested"]]
        self.assertGreater(len(picked), 0)

        draft = generate_dynamic_draft(report, {**ctx_payload, "selected_evidence": picked})
        unique_edit = "سطر تعديل نهائي للتحقق من آخر نسخة"
        edited_sections = dict(draft["sections"])
        edited_sections["response"] = unique_edit
        export_payload = {**ctx_payload, "selected_evidence": picked, "sections": edited_sections}

        # تصديرات المسودة الـ6 (التحقق من العربية، آخر تعديل، الخصوصية، وبنية الملف الحقيقية)
        d_md = export_draft_markdown(report, export_payload).decode("utf-8")
        d_txt = export_draft_txt(report, export_payload).decode("utf-8")
        d_docx_raw = export_draft_docx(report, export_payload)
        d_xlsx_raw = export_draft_xlsx(report, export_payload)
        d_pptx_raw = export_draft_pptx(report, export_payload)

        d_docx_xml = _read_zip_all_xml_text(d_docx_raw)
        d_xlsx_xml = _read_zip_all_xml_text(d_xlsx_raw)
        d_pptx_xml = _read_zip_all_xml_text(d_pptx_raw)

        # التحقق من ورقتي Excel ومن وجود 5 شرائح PowerPoint
        _, xlsx_sheets, _ = read_xlsx_sheet(d_xlsx_raw)
        self.assertEqual(xlsx_sheets, ["المسودة", "مراجع الأدلة"])
        with zipfile.ZipFile(io.BytesIO(d_pptx_raw), "r") as zf:
            slide_files = [n for n in zf.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)]
            self.assertEqual(len(slide_files), 5)

        for label, txt in [
            ("draft_md", d_md),
            ("draft_txt", d_txt),
            ("draft_docx", d_docx_xml),
            ("draft_xlsx", d_xlsx_xml),
            ("draft_pptx", d_pptx_xml),
        ]:
            self.assertIn(unique_edit, txt, f"آخر تعديل غير موجود في {label}")
            self.assertIn("الملف المرفوع", txt, f"وسم مصدر الأرقام غير موجود في {label}")
            self.assertIn("متوسط الشدّة: 3.7 من 5", txt, f"صيغة متوسط الشدّة مفقودة في {label}")
            self.assertIn("جاوبوا: 10 من أصل 10 مؤهّلين", txt, f"عدد من جاوبوا مفقود في {label}")
            # التحقق تحديداً أن السطر/المرجع الخاص بمتوسط الشدّة لا يحتوي 100.0%
            if label in ("draft_md", "draft_txt"):
                sev_lines = [ln for ln in txt.splitlines() if "متوسط الشدّة: 3.7 من 5" in ln]
                self.assertTrue(sev_lines)
                for ln in sev_lines:
                    self.assertNotIn("100.0%", ln, f"ظهر 100.0% في سطر متوسط الشدّة في {label}: {ln}")
            for tok in sensitive_tokens:
                self.assertNotIn(tok, txt, f"تسريب ({tok}) في {label}")

        # التأكد من بقاء نسب الخيارات العادية كما هي
        self.assertIn("66.7%", d_md)
        self.assertIn("50.0%", d_md)

        if find_local_browser():
            d_pdf = export_draft_pdf(report, export_payload)
            self.assertTrue(d_pdf.startswith(b"%PDF-"))
            self.assertGreater(len(d_pdf), 10000)

    def test_file_b_no_id_insufficient_impact_and_small_sample(self) -> None:
        file_b = _build_file_b()
        prev = inspect_workbook(file_b, "synth_b.xlsx")
        self.assertEqual(prev["selected_sheet"], "استطلاع_ميداني")
        self.assertEqual(prev["selected_header_row"], 1)

        report = analyze_with_schema(
            file_b,
            "synth_b.xlsx",
            {
                "sheet_name": "استطلاع_ميداني",
                "header_row": 1,
                "columns": [
                    {"col_index": 0, "col_type": "single", "role": "context_group"},
                    {"col_index": 1, "col_type": "single", "role": "priority_demand"},
                ],
            },
        )
        self.assertFalse(report["summary"]["has_reliable_id"])
        self.assertIsNone(report["summary"]["duplicate_id_groups"])
        self.assertEqual(report["summary"]["total_responses"], 7)

        q_reg = next(q for q in report["questions"] if q["col_index"] == 0)
        small_row = next(r for r in q_reg["rows"] if r["label"] == "حي ب")
        self.assertTrue(small_row["small_sample"])

        ctx = {
            "initiative_name": "نشاط ثقافي اختباري",
            "governorates": ["حلب"],
            "sector": "الحماية والمشاركة المجتمعية",
            "target_group": "أطفال ويافعون",
            "team_notes": "يريد الفريق اختبار صياغة مسودة دون مؤشرات أثر أو عوائق.",
        }
        sug = suggest_evidence(report, ctx)
        self.assertFalse(sug["sufficiency"]["has_impact_severity"])
        self.assertFalse(sug["sufficiency"]["has_barrier"])
        self.assertIn("البيانات ما بتكفي", sug["sufficiency"]["impact_message"])
        self.assertIn("البيانات ما بتكفي", sug["sufficiency"]["barrier_message"])

        draft = generate_dynamic_draft(report, {**ctx, "selected_evidence": []})
        self.assertIn("البيانات ما بتكفي", draft["sections"]["importance"])
        self.assertIn("البيانات ما بتكفي", draft["sections"]["factors"])

    def test_http_replace_file_flow_no_mixing(self) -> None:
        STATE.reset()
        server = create_server("127.0.0.1", 0)
        port = server.server_address[1]
        t = threading.Thread(target=server.serve_forever, daemon=True)
        t.start()
        base = f"http://127.0.0.1:{port}"
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        try:
            # رفع الملف أ
            req_a = urllib.request.Request(
                f"{base}/api/inspect",
                data=_build_file_a(),
                method="POST",
                headers={"X-Filename": urllib.parse.quote("ملف_أ.xlsx")},
            )
            with opener.open(req_a) as r:
                pa = json.loads(r.read().decode("utf-8"))
                self.assertEqual(pa["preview"]["selected_sheet"], "بيانات_ورشة")

            # استبداله بالملف ب ← يجب تصفير التقرير السابق وعدم خلط البيانات
            req_b = urllib.request.Request(
                f"{base}/api/inspect",
                data=_build_file_b(),
                method="POST",
                headers={"X-Filename": urllib.parse.quote("ملف_ب.xlsx")},
            )
            with opener.open(req_b) as r:
                pb = json.loads(r.read().decode("utf-8"))
                self.assertEqual(pb["preview"]["selected_sheet"], "استطلاع_ميداني")

            with opener.open(f"{base}/api/state") as r:
                st = json.loads(r.read().decode("utf-8"))
                self.assertEqual(st["filename"], "ملف_ب.xlsx")
                self.assertIsNone(st["report"])

            # تحليل الملف ب ثم تجربة تحليل فاشل ← يجب مسح التقرير وعدم عرض بيانات قديمة
            ok_cfg = {
                "sheet_name": "استطلاع_ميداني",
                "header_row": 1,
                "columns": [
                    {"col_index": 0, "col_type": "single", "role": "context_group"},
                    {"col_index": 1, "col_type": "single", "role": "priority_demand"},
                ],
            }
            req_ok = urllib.request.Request(
                f"{base}/api/analyze",
                data=json.dumps(ok_cfg, ensure_ascii=False).encode("utf-8"),
                method="POST",
                headers={"Content-Type": "application/json"},
            )
            with opener.open(req_ok) as r:
                rep = json.loads(r.read().decode("utf-8"))
                self.assertTrue(rep["ok"])
                self.assertEqual(rep["report"]["summary"]["total_responses"], 7)

            # إرسال صف عناوين خاطئ لفشل التحليل
            bad_cfg = {"sheet_name": "استطلاع_ميداني", "header_row": 999, "columns": ok_cfg["columns"]}
            req_bad = urllib.request.Request(
                f"{base}/api/analyze",
                data=json.dumps(bad_cfg, ensure_ascii=False).encode("utf-8"),
                method="POST",
                headers={"Content-Type": "application/json"},
            )
            with self.assertRaises(urllib.error.HTTPError) as http_err:
                opener.open(req_bad)
            self.assertEqual(http_err.exception.code, 400)
            with opener.open(f"{base}/api/state") as r:
                st2 = json.loads(r.read().decode("utf-8"))
                self.assertIsNone(st2["report"])
        finally:
            server.shutdown()
            server.server_close()


if __name__ == "__main__":
    unittest.main()
