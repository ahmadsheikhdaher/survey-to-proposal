<div dir="rtl">

# من الاستبيان إلى مقترح التمويل | Survey to Funding Proposal

أداة محلية لتحويل ردود استبيانات Excel إلى نتائج قابلة للتحقق وأدلّة تساعد الفرق على إعداد مسودة مقترح تمويل باللغة العربية.

**[جرّب الديمو ببيانات تجريبية · Try the live demo](https://ahmadsheikhdaher.github.io/survey-to-proposal/)**

**المحتويات:** [فكرة المشروع](#فكرة-المشروع) · [المزايا](#المزايا) · [لقطات من التطبيق](#لقطات-من-التطبيق) · [التشغيل والاختبار](#التشغيل-والاختبار) · [خريطة المجلدات](#خريطة-المجلدات) · [توثيق API](#توثيق-الواجهات-البرمجية-api)

## فكرة المشروع

خلال عملي مع فريق دويت، كنا نجمع ردود الاستبيانات عبر Microsoft Forms. وكان علينا تنظيف ملفات Excel وفرز الردود وحساب النتائج والرجوع إلى الأسئلة الأصلية قبل كتابة مقترحات التمويل. بنيت هذا النموذج لتسهيل هذه الخطوات المتكررة.

صمّمت مسار العمل وحدّدت قواعد التحقق وطوّرت النموذج بمساعدة أدوات البرمجة بالذكاء الاصطناعي. الحسابات وقالب المسودة ينفّذان محلياً وفق قواعد محددة، دون استدعاء نموذج ذكاء اصطناعي لتوليد النص أو حساب الأرقام.

## المزايا

| الخطوة | ما تقدمه الأداة |
| --- | --- |
| إدخال البيانات | رفع Excel واقتراح مطابقة الأعمدة مع مراجعة المستخدم |
| التحليل | حساب النتائج والنسب، وتوضيح المفقود وحجب البيانات الشخصية |
| الأدلة | اقتراح أدلة مرتبطة بالسؤال والعدد والمقام |
| المسودة | اختيار الأدلة وتعديل مسودة المقترح قبل التنزيل |
| التصدير | الردود: Excel وCSV وMarkdown وJSON؛ المسودة: Markdown وTXT وWord وExcel وPDF وPowerPoint |
| الواجهة | العربية والإنجليزية |

## كيف تستخدمها؟

جرّب الديمو أولاً لترى مثالاً ببيانات اصطناعية، أو شغّل النسخة المحلية لرفع ملف Excel جديد. راجع مطابقة الأعمدة، اطّلع على النتائج، اختر الأدلة، ثم عدّل المسودة ونزّلها.

**حدود النسخة:** نموذج أولي محلي لمستخدم واحد، لا يمثل خدمة استضافة عامة للملفات. ينتج مسودة مبنية على الأدلة، وليس طلب تمويل كاملاً. جميع بيانات العرض والاختبارات اصطناعية؛ لا يتضمن المستودع ردود استبيان فعلية.

</div>

## لقطات من التطبيق

**١. شاشة رفع ملف الاستبيان**

![شاشة رفع Excel](screenshots/01-upload.png)

**٢. مسودة قابلة للتعديل والتنزيل، ببيانات اختبار اصطناعية**

![شاشة المسودة والتصدير](screenshots/02-draft.png)

---

## التشغيل والاختبار

المتطلبات: **Python 3.9+** (مكتبة Python القياسية فقط — لا حاجة لـ `pip install`).

```powershell
# من داخل مجلد المشروع
python app.py
# يفتح محلياً على http://127.0.0.1:8000
# لمنفذ مختلف دون فتح المتصفح تلقائياً:
python app.py --port 8015 --no-browser

# تشغيل الاختبارات الآلية (تستخدم بيانات اصطناعية داخل tests/ فقط)
python -m unittest discover -s tests -v
```

> لتصدير **PDF** فقط: يحتاج **Microsoft Edge** أو **Google Chrome** مثبّتاً محلياً (وضع `headless` دون إنترنت).

---

## خريطة المجلدات

```text
survey-to-proposal/
├── app.py                # خادم HTTP محلي وتوجيه نقاط النهاية (API) والملفات الثابتة
├── xlsx_reader.py        # قراءة ملفات .xlsx (قائمة الأوراق والصفوف) بمكتبة قياسية
├── schema_detector.py    # اقتراح صف العناوين، نوع العمود، الفاصل، والدور التحليلي
├── analyzer.py           # التحليل الحتمي حسب إعداد الأعمدة المؤكّد (مع حماية العينات الصغيرة)
├── evidence_engine.py    # ترتيب الأدلة، التحقق من كفاية البيانات، وتوليد إطار المسودة
├── ooxml_writers.py      # توليد ملفات Excel (.xlsx) وWord (.docx) وPowerPoint (.pptx) حقيقية
├── pdf_writer.py         # توليد PDF عربي/إنكليزي بخطوط مضمّنة عبر متصفح محلي
├── exporter.py           # واجهة التصدير الموحّدة للردود (4 صيغ) والمسودة (6 صيغ)
├── static/
│   ├── tokens.css        # متغيّرات الألوان والمسافات والزوايا والخط والحركة وربط local()
│   ├── styles.css        # مكوّنات الواجهة (أزرار، بطاقات، جداول، خطوات) بدعم RTL/LTR
│   ├── i18n.js           # جميع ترجمات الواجهة (AR / EN) في مكان واحد
│   ├── index.html        # هيكل الشاشات الثلاث (الرفع/المطابقة، النتائج/الردود، المقترح)
│   └── app.js            # حالة الواجهة، التبديل بين اللغتين، واستدعاء الـ API
└── tests/
    └── test_generic_app.py  # اختبارات شاملة بملفّين اصطناعيين ومقارنة حسابية مستقلة
```

---

## تدفّق البيانات

```text
Excel (.xlsx)
  → xlsx_reader.py (قراءة الأوراق والصفوف)
  → schema_detector.py (معاينة واقتراح نوع ودور وفاصل كل عمود)
  → [تأكيد المستخدم لإعداد الأعمدة]
  → analyzer.py (حساب المؤهلين/الصالح/المفقود، فصل الشدّة عن عدد المجيبين، حجب البيانات الشخصية)
  → evidence_engine.py (اقتراح وترتيب الأدلة + توليد مسودة ديناميكية مع مراجع كل رقم)
  → exporter.py (ooxml_writers.py / pdf_writer.py) → تنزيل الملفات من آخر تعديل
```

---

## توثيق الواجهات البرمجية (API)

| المسار | الطريقة | المدخلات | المخرجات |
|---|---|---|---|
| `/api/health` | `GET` | — | `{ ok, pdf_available, pdf_engine, governorates, sectors }` |
| `/api/state` | `GET` | — | `{ ok, has_file, filename, preview, report }` |
| `/api/reset` | `POST` | — | `{ ok }` (يمسح الملف والمعاينة والتحليل) |
| `/api/inspect` | `POST` | جسم ملف `.xlsx` ثنائي + ترويسة `X-Filename` (مشفّرة URL) | `{ ok, preview }` (ويصفّر التحليل السابق) |
| `/api/inspect-sheet` | `POST` | `{ sheet_name, header_row? }` | `{ ok, preview }` (ويصفّر التحليل السابق) |
| `/api/analyze` | `POST` | `{ sheet_name, header_row, columns[] }` | `{ ok, report }` (عند الفشل يصفّر التقرير السابق ويُرجع `400`) |
| `/api/recluster-open` | `POST` | `{ col_index, clusters }` | `{ ok, report }` |
| `/api/export/responses.{xlsx\|csv\|md\|json}` | `GET` | — | ملف الردود المنظّفة (دون معرّفات أو بيانات شخصية) |
| `/api/proposal/suggest-evidence` | `POST` | سياق المبادرة JSON | `{ ok, suggestion: { context, items, sufficiency } }` |
| `/api/proposal/generate` | `POST` | سياق المبادرة + `selected_evidence[]` | `{ ok, draft: { context, sections, references, warnings } }` |
| `/api/proposal/export/{md\|txt\|docx\|xlsx\|pdf\|pptx}` | `POST` | سياق المبادرة + `selected_evidence[]` + `sections{}` المعدّلة | ملف ثنائي حقيقي بالصيغة المطلوبة |

---

## خط ثمانية المحلي (Thmanyah Sans)

- **لا توجد ملفات خط داخل المستودع** ولا تنزيل بدائل من الإنترنت.
- في `static/tokens.css` يُربط الخط عبر `@font-face { src: local(...) }` باستخدام الأسماء الداخلية للأوزان المثبّتة (`Light 300`، `Regular 400`، `Medium 500`، `Bold 700`، `Black 900`):
  - `thmanyah sans Light` / `thmanyahsans-Light`
  - `thmanyah sans Regular` / `thmanyahsans-Regular`
  - `thmanyah sans Medium` / `thmanyahsans-Medium`
  - `thmanyah sans Bold` / `thmanyahsans-Bold`
  - `thmanyah sans Black` / `thmanyahsans-Black`
- **الإعداد على جهاز آخر**: ثبّت حزمة خط `thmanyah sans` المرخّصة لك على النظام (Windows: تثبيت ملفات `.otf`؛ macOS: Font Book)، وسيعمل تلقائياً دون أي تعديل في الشيفرة. إذا لم يكن الخط مثبّتاً سيتراجع المتصفح إلى `IBM Plex Sans Arabic` ثم خط النظام الافتراضي.
- لا يعتمد التطبيق الأساسي على أي مسارات خاصة بجهاز المطوّر.

---

## أمثلة سريعة للصيانة

1. **تغيير لون الزر الأساسي**: عدّل `--primary` و`--primary-hover` في `static/tokens.css` فقط.
2. **تعديل أو إضافة نص/ترجمة واجهة**: عدّل `STRINGS.ar` و`STRINGS.en` في `static/i18n.js`، ثم ضع `data-i18n="key"` على العنصر في `static/index.html`.
3. **إضافة قاعدة تحليل أو دور عمود جديد**: عدّل `ANALYTICAL_ROLES` في `schema_detector.py` ومنطق الحساب في `analyzer.py` ثم قواعد الترتيب في `evidence_engine.py`.
4. **إضافة صيغة تصدير جديدة**: أضف دالة `export_draft_<ext>` في `exporter.py`، واربطها بفرع جديد داخل `/api/proposal/export/` في `app.py`، وأضف زرها في `static/index.html`.
5. **ما الذي تختبره بعد كل تعديل**:
   - فحص JS: `node --check static/i18n.js` و`node --check static/app.js`
   - اختبارات Python: `python -m unittest discover -s tests -v`
   - مسار المتصفح بالعربي والإنكليزي على ديسكتوب وموبايل: رفع ملف ← مطابقة الأعمدة ← نتائج ← ردود ← مسودة ← تبديل اللغة دون فقدان الحالة ← استبدال الملف ← تنزيل المسودة.

---

**English summary:** A local Python prototype for turning Excel survey responses into traceable evidence and an editable Arabic funding-proposal draft. It includes a bilingual interface, human review, and multiple export formats. Analysis uses local rules, not an AI model. The public demo uses synthetic data.
