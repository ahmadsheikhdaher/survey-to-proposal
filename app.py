# -*- coding: utf-8 -*-
"""
خادم الويب المحلي لتطبيق «من الاستبيان لمقترح التمويل».
يعمل على 127.0.0.1 فقط، دون أي خدمات خارجية أو مدفوعة أو بيانات افتراضية.
"""

from __future__ import annotations

import argparse
import json
import mimetypes
import threading
import urllib.parse
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, Optional

from analyzer import SurveyAnalysisError, analyze_with_schema
from evidence_engine import DraftValidationError, generate_dynamic_draft, suggest_evidence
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
from pdf_writer import PdfExportError, find_local_browser
from schema_detector import SYRIAN_GOVERNORATES, SUPPORT_SECTORS, inspect_workbook
from xlsx_reader import XlsxReadError

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
MAX_UPLOAD_BYTES = 25 * 1024 * 1024


class AppState:
    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._xlsx_bytes: Optional[bytes] = None
        self._filename: str = ""
        self._preview: Optional[Dict[str, Any]] = None
        self._report: Optional[Dict[str, Any]] = None

    def set_uploaded(self, data: bytes, filename: str, preview: Dict[str, Any]) -> None:
        with self._lock:
            self._xlsx_bytes = data
            self._filename = filename
            self._preview = preview
            self._report = None  # تصفير التحليل السابق منعاً لخلط بيانات ملفين

    def update_preview(self, preview: Dict[str, Any]) -> None:
        with self._lock:
            self._preview = preview

    def set_report(self, report: Optional[Dict[str, Any]]) -> None:
        with self._lock:
            self._report = report

    def get_snapshot(self) -> Dict[str, Any]:
        with self._lock:
            return {
                "xlsx_bytes": self._xlsx_bytes,
                "filename": self._filename,
                "preview": self._preview,
                "report": self._report,
            }

    def reset(self) -> None:
        with self._lock:
            self._xlsx_bytes = None
            self._filename = ""
            self._preview = None
            self._report = None


STATE = AppState()


def _attachment_header(utf8_name: str, ascii_name: str) -> str:
    return f'attachment; filename="{ascii_name}"; filename*=UTF-8\'\'{urllib.parse.quote(utf8_name)}'


class SurveyRequestHandler(BaseHTTPRequestHandler):
    server_version = "SurveyToProposalLocal/2.0"

    def log_message(self, format: str, *args: Any) -> None:
        pass

    def _send_json(self, payload: Dict[str, Any], status: int = 200) -> None:
        raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def _send_bytes(
        self,
        data: bytes,
        content_type: str,
        utf8_filename: Optional[str] = None,
        ascii_filename: Optional[str] = None,
        status: int = 200,
    ) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        if utf8_filename and ascii_filename:
            self.send_header("Content-Disposition", _attachment_header(utf8_name=utf8_filename, ascii_name=ascii_filename))
        self.end_headers()
        self.wfile.write(data)

    def _read_json_body(self) -> Optional[Dict[str, Any]]:
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            length = 0
        if length <= 0 or length > 5 * 1024 * 1024:
            return None
        try:
            obj = json.loads(self.rfile.read(length).decode("utf-8"))
            return obj if isinstance(obj, dict) else None
        except Exception:
            return None

    def _serve_static(self, rel_path: str) -> None:
        clean_rel = rel_path.lstrip("/") or "index.html"
        target = (STATIC_DIR / clean_rel).resolve()
        try:
            target.relative_to(STATIC_DIR.resolve())
        except ValueError:
            self._send_json({"ok": False, "message": "مسار غير مسموح."}, HTTPStatus.FORBIDDEN)
            return
        if not target.is_file():
            self._send_json({"ok": False, "message": "الملف غير موجود."}, HTTPStatus.NOT_FOUND)
            return
        mime, _ = mimetypes.guess_type(str(target))
        mime = mime or "application/octet-stream"
        if mime.startswith("text/") or mime in ("application/javascript", "application/json"):
            mime += "; charset=utf-8"
        self._send_bytes(target.read_bytes(), mime)

    def do_GET(self) -> None:
        path = urllib.parse.urlparse(self.path).path

        if path == "/api/health":
            browser_path = find_local_browser()
            self._send_json({
                "ok": True,
                "pdf_available": bool(browser_path),
                "pdf_engine": Path(browser_path).name if browser_path else "",
                "governorates": SYRIAN_GOVERNORATES,
                "sectors": SUPPORT_SECTORS,
            })
            return

        if path == "/api/state":
            snap = STATE.get_snapshot()
            self._send_json({
                "ok": True,
                "has_file": snap["xlsx_bytes"] is not None,
                "filename": snap["filename"],
                "preview": snap["preview"],
                "report": snap["report"],
            })
            return

        if path.startswith("/api/export/responses."):
            ext = path.rsplit(".", 1)[-1].lower()
            snap = STATE.get_snapshot()
            report = snap["report"]
            if report is None:
                self._send_json({"ok": False, "message": "لا يوجد تحليل جاهز للتصدير بعد."}, HTTPStatus.BAD_REQUEST)
                return
            if ext == "xlsx":
                data = export_responses_xlsx(report)
                self._send_bytes(
                    data,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    "الردود_المنظفة.xlsx",
                    "cleaned_responses.xlsx",
                )
            elif ext == "csv":
                data = export_responses_csv(report)
                self._send_bytes(data, "text/csv; charset=utf-8", "الردود_المنظفة.csv", "cleaned_responses.csv")
            elif ext == "md":
                data = export_responses_markdown(report)
                self._send_bytes(data, "text/markdown; charset=utf-8", "الردود_المنظفة.md", "cleaned_responses.md")
            elif ext == "json":
                data = export_responses_json(report)
                self._send_bytes(data, "application/json; charset=utf-8", "الردود_المنظفة.json", "cleaned_responses.json")
            else:
                self._send_json({"ok": False, "message": "صيغة التصدير غير مدعومة."}, HTTPStatus.NOT_FOUND)
            return

        if path in ("/", "/index.html"):
            self._serve_static("index.html")
            return
        if path in ("/tokens.css", "/styles.css", "/i18n.js", "/app.js"):
            self._serve_static(path.lstrip("/"))
            return
        if path.startswith("/static/"):
            self._serve_static(path[len("/static/"):])
            return

        self._send_json({"ok": False, "message": "الصفحة غير موجودة."}, HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        path = urllib.parse.urlparse(self.path).path

        if path == "/api/reset":
            STATE.reset()
            self._send_json({"ok": True})
            return

        if path == "/api/inspect":
            try:
                length = int(self.headers.get("Content-Length", "0"))
            except ValueError:
                length = 0
            if length <= 0:
                self._send_json({"ok": False, "message": "لم يتم استلام أي ملف."}, HTTPStatus.BAD_REQUEST)
                return
            if length > MAX_UPLOAD_BYTES:
                self._send_json({"ok": False, "message": "حجم الملف أكبر من الحد المسموح (25 ميغابايت)."}, HTTPStatus.REQUEST_ENTITY_TOO_LARGE)
                return
            raw_name = urllib.parse.unquote(self.headers.get("X-Filename", "uploaded.xlsx")).strip()
            filename = Path(raw_name).name or "uploaded.xlsx"
            if not filename.lower().endswith(".xlsx"):
                self._send_json({"ok": False, "message": "يرجى اختيار ملف Excel بصيغة .xlsx فقط."}, HTTPStatus.BAD_REQUEST)
                return

            body = self.rfile.read(length)
            try:
                preview = inspect_workbook(body, filename)
            except (XlsxReadError, ValueError) as exc:
                STATE.reset()
                self._send_json({"ok": False, "message": str(exc)}, HTTPStatus.BAD_REQUEST)
                return
            except Exception:
                STATE.reset()
                self._send_json({"ok": False, "message": "تعذر فحص الملف. تأكد أنه ملف Excel (.xlsx) سليم."}, HTTPStatus.INTERNAL_SERVER_ERROR)
                return

            STATE.set_uploaded(body, filename, preview)
            self._send_json({"ok": True, "preview": preview})
            return

        if path == "/api/inspect-sheet":
            snap = STATE.get_snapshot()
            if not snap["xlsx_bytes"]:
                self._send_json({"ok": False, "message": "ارفع ملف Excel أولاً."}, HTTPStatus.BAD_REQUEST)
                return
            payload = self._read_json_body() or {}
            sheet_name = str(payload.get("sheet_name") or "").strip() or None
            hdr_raw = payload.get("header_row")
            hdr_row = int(hdr_raw) if str(hdr_raw or "").isdigit() else None
            try:
                preview = inspect_workbook(snap["xlsx_bytes"], snap["filename"], sheet_name, hdr_row)
            except (XlsxReadError, ValueError) as exc:
                self._send_json({"ok": False, "message": str(exc)}, HTTPStatus.BAD_REQUEST)
                return
            STATE.update_preview(preview)
            STATE.set_report(None)  # لا نُبقي نتائج قديمة لا تطابق الورقة/الصف الجديد
            self._send_json({"ok": True, "preview": preview})
            return

        if path == "/api/analyze":
            snap = STATE.get_snapshot()
            if not snap["xlsx_bytes"]:
                STATE.set_report(None)
                self._send_json({"ok": False, "message": "ارفع ملف Excel أولاً."}, HTTPStatus.BAD_REQUEST)
                return
            payload = self._read_json_body()
            if not payload:
                STATE.set_report(None)
                self._send_json({"ok": False, "message": "إعدادات التحليل غير صالحة."}, HTTPStatus.BAD_REQUEST)
                return
            try:
                report = analyze_with_schema(snap["xlsx_bytes"], snap["filename"], payload)
            except SurveyAnalysisError as exc:
                STATE.set_report(None)
                self._send_json({"ok": False, "message": str(exc)}, HTTPStatus.BAD_REQUEST)
                return
            except Exception:
                STATE.set_report(None)
                self._send_json({"ok": False, "message": "حدث خطأ غير متوقع أثناء تحليل البيانات."}, HTTPStatus.INTERNAL_SERVER_ERROR)
                return
            STATE.set_report(report)
            self._send_json({"ok": True, "report": report})
            return

        if path == "/api/recluster-open":
            snap = STATE.get_snapshot()
            if not snap["xlsx_bytes"] or not snap["report"]:
                self._send_json({"ok": False, "message": "لا يوجد تحليل حالي."}, HTTPStatus.BAD_REQUEST)
                return
            payload = self._read_json_body() or {}
            try:
                target_ci = int(payload.get("col_index"))
            except (ValueError, TypeError):
                self._send_json({"ok": False, "message": "رقم العمود غير صالح."}, HTTPStatus.BAD_REQUEST)
                return
            clusters_text = payload.get("clusters", "")
            cfg = json.loads(json.dumps(snap["report"]["config_used"], ensure_ascii=False))
            updated = False
            for c in cfg["columns"]:
                if int(c["col_index"]) == target_ci:
                    c["text_clusters"] = clusters_text
                    updated = True
                    break
            if not updated:
                self._send_json({"ok": False, "message": "العمود غير موجود في التحليل."}, HTTPStatus.NOT_FOUND)
                return
            try:
                new_report = analyze_with_schema(snap["xlsx_bytes"], snap["filename"], cfg)
            except SurveyAnalysisError as exc:
                self._send_json({"ok": False, "message": str(exc)}, HTTPStatus.BAD_REQUEST)
                return
            STATE.set_report(new_report)
            self._send_json({"ok": True, "report": new_report})
            return

        if path in ("/api/proposal/suggest-evidence", "/api/proposal/generate"):
            report = STATE.get_snapshot()["report"]
            if not report:
                self._send_json({"ok": False, "message": "حلّل ملف Excel أولاً قبل بناء المسودة.", "missing_inputs": []}, HTTPStatus.BAD_REQUEST)
                return
            payload = self._read_json_body()
            if not payload:
                self._send_json({"ok": False, "message": "بيانات الطلب غير صالحة.", "missing_inputs": []}, HTTPStatus.BAD_REQUEST)
                return
            try:
                if path.endswith("suggest-evidence"):
                    result = suggest_evidence(report, payload)
                    self._send_json({"ok": True, "suggestion": result})
                else:
                    draft = generate_dynamic_draft(report, payload)
                    self._send_json({"ok": True, "draft": draft})
            except DraftValidationError as exc:
                self._send_json({"ok": False, "message": exc.message, "missing_inputs": exc.missing_inputs}, HTTPStatus.BAD_REQUEST)
            return

        if path.startswith("/api/proposal/export/"):
            fmt = path.rsplit("/", 1)[-1].lower()
            report = STATE.get_snapshot()["report"]
            if not report:
                self._send_json({"ok": False, "message": "حلّل ملف Excel أولاً قبل التصدير."}, HTTPStatus.BAD_REQUEST)
                return
            payload = self._read_json_body()
            if not payload:
                self._send_json({"ok": False, "message": "بيانات المسودة غير صالحة."}, HTTPStatus.BAD_REQUEST)
                return
            try:
                if fmt == "md":
                    data = export_draft_markdown(report, payload)
                    self._send_bytes(data, "text/markdown; charset=utf-8", "مسودة_المقترح.md", "proposal_draft.md")
                elif fmt == "txt":
                    data = export_draft_txt(report, payload)
                    self._send_bytes(data, "text/plain; charset=utf-8", "مسودة_المقترح.txt", "proposal_draft.txt")
                elif fmt == "docx":
                    data = export_draft_docx(report, payload)
                    self._send_bytes(
                        data,
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        "مسودة_المقترح.docx",
                        "proposal_draft.docx",
                    )
                elif fmt == "xlsx":
                    data = export_draft_xlsx(report, payload)
                    self._send_bytes(
                        data,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        "مسودة_المقترح.xlsx",
                        "proposal_draft.xlsx",
                    )
                elif fmt == "pdf":
                    data = export_draft_pdf(report, payload)
                    self._send_bytes(data, "application/pdf", "مسودة_المقترح.pdf", "proposal_draft.pdf")
                elif fmt == "pptx":
                    data = export_draft_pptx(report, payload)
                    self._send_bytes(
                        data,
                        "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        "مسودة_المقترح.pptx",
                        "proposal_draft.pptx",
                    )
                else:
                    self._send_json({"ok": False, "message": "صيغة التصدير غير مدعومة."}, HTTPStatus.NOT_FOUND)
            except DraftValidationError as exc:
                self._send_json({"ok": False, "message": exc.message, "missing_inputs": exc.missing_inputs}, HTTPStatus.BAD_REQUEST)
            except PdfExportError as exc:
                self._send_json({"ok": False, "message": str(exc)}, HTTPStatus.SERVICE_UNAVAILABLE)
            return

        self._send_json({"ok": False, "message": "المسار غير مدعوم."}, HTTPStatus.NOT_FOUND)


def create_server(host: str = "127.0.0.1", port: int = 8000) -> ThreadingHTTPServer:
    return ThreadingHTTPServer((host, port), SurveyRequestHandler)


def main() -> None:
    parser = argparse.ArgumentParser(description="من الاستبيان لمقترح التمويل - تطبيق ويب محلي عام")
    parser.add_argument("--host", default="127.0.0.1", help="عنوان الاستماع المحلي (الافتراضي: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8000, help="رقم المنفذ (الافتراضي: 8000)")
    parser.add_argument("--no-browser", action="store_true", help="عدم فتح المتصفح تلقائياً")
    args = parser.parse_args()

    server = create_server(args.host, args.port)
    url = f"http://{args.host}:{args.port}"
    print("=" * 60)
    print("تطبيق: من الاستبيان لمقترح التمويل (النسخة المحلية العامة)")
    print(f"الرابط المحلي: {url}")
    print("لإيقاف التطبيق اضغط Ctrl+C")
    print("=" * 60)
    if not args.no_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nتم إيقاف الخادم المحلي بنجاح.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
