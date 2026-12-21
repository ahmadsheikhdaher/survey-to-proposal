/*
 * ملف الترجمات الوحيد لنصوص الواجهة فقط (AR / EN).
 * لا يُترجَم أي محتوى من ردود الاستبيان أو عناوين أعمدته أو نص المسودة.
 * لإضافة أو تعديل نص واجهة: عدّل هنا فقط.
 */
(() => {
  "use strict";

  const STRINGS = {
    ar: {
      appTitle: "من الاستبيان لمقترح التمويل",
      appSubtitle: "محلي — بدون خدمات خارجية",
      privacyPill: "البيانات الشخصية مستبعدة افتراضياً",
      langToggleAria: "تبديل اللغة إلى الإنكليزية",
      langToggleLabel: "EN",

      uploadHeadlineEmpty: "ارفع ملف Excel (.xlsx)",
      uploadHeadlineFile: "الملف: {name}",
      uploadSubEmpty: "اسحب الملف أو اضغط للاختيار.",
      uploadSubFile: "اختر ملف .xlsx جديد لاستبداله.",
      browseBtnEmpty: "اختيار ملف",
      browseBtnFile: "استبدال الملف",
      retryBtn: "إعادة المحاولة",
      statusInspecting: "جاري فحص «{name}»...",
      statusRefreshing: "جاري تحديث المعاينة...",
      statusAnalyzing: "جاري التحليل...",
      errOnlyXlsx: "اختر ملفاً بصيغة .xlsx فقط (احفظه كـ Excel Workbook وأعد المحاولة).",
      errInspectGeneric: "تعذر قراءة الملف. تأكد أنه .xlsx سليم وأعد الاختيار.",
      errNetwork: "تعذر الاتصال بالخادم المحلي. تأكد أن التطبيق شغّال وأعد المحاولة.",
      errAnalyzeSuffix: "عدّل صف العناوين أو الأعمدة ثم أعد المحاولة.",
      confirmReplace: "في تعديلات غير محفوظة. تستبدل الملف وتصفّر المسودة؟",

      pendingBanner: "الملف «{name}» — بانتظار اعتماد التحليل",
      schemaTitle: "مطابقة الأعمدة",
      schemaSub: "راجع الورقة وصف العناوين ونوع كل عمود قبل التحليل.",
      collapseBtn: "طيّ",
      sheetLabel: "الورقة",
      headerRowLabel: "صف العناوين",
      refreshPreviewBtn: "تحديث المعاينة",
      previewRowsSummary: "معاينة الصفوف الأولى",
      thColumn: "العمود",
      thSample: "عيّنة",
      thType: "النوع",
      thDelimiter: "الفاصل (للمتعدد)",
      thRole: "الدور",
      thCondition: "شرطي (اختياري)",
      noCondition: "— بلا شرط —",
      noDelim: "— اختر فاصلاً —",
      condValPlaceholder: "القيمة الشرطية (مثل: نعم)",
      dataRowsEst: "صفوف البيانات: {count}",
      runAnalyzeBtn: "اعتماد وتحليل",
      noIdNotice: "ما في عمود معرّف واضح؛ اختره يدوياً كـ«معرّف الرد» إن وجد، وإلا ما بينكشف التكرار.",
      sheetRowCount: "{name} ({count} صف)",

      statTotalLabel: "عدد الردود",
      statTotalMeta: "ورقة «{sheet}» — صف العناوين {row}",
      statDupLabel: "المعرّفات المكررة",
      statDupUnavailable: "غير متوفر",
      statDupNoIdMeta: "بلا عمود معرّف موثوق",
      statDupHasRows: "{count} صف مكرّر (بدون حذف)",
      statDupCleanMeta: "حسب عمود المعرّف المعتمد",
      alertsTitle: "تنبيهات الحساب",

      tabResults: "النتائج",
      tabResponses: "الردود",
      tabProposal: "مسودة المقترح",
      tabProposalMeta: "٣ خطوات",
      reopenSchemaBtn: "تعديل الأعمدة",

      roleFilterLabel: "الدور",
      questionFilterLabel: "السؤال",
      allOption: "الكل",
      noMatchingCols: "لا توجد أعمدة مطابقة للتصفية.",
      emptyValidAnswers: "لا توجد إجابات صالحة لعرضها.",
      emptyOpenClusters: "أدخل مفردات تجميع معلنة أعلاه لعرض التجميعات.",
      answeredPill: "{valid} من {eligible} مؤهّلين أجابوا",
      missingPill: "مفقود: {count}",
      condBadge: "شرطي: {label}",
      smallSampleFull: "عينة صغيرة (<5) — لا يُعمَّم",
      smallSampleShort: "عينة صغيرة",
      noGeneralize: "لا يُعمَّم",
      medianLabel: "الوسيط:",
      meanSeverityFmt: "متوسط الشدّة: {mean}{scale}",
      meanOtherFmt: "المتوسط: {mean}{scale}",
      scaleOfFmt: " من {max}",
      respondedFmt: "جاوبوا: {valid} من أصل {eligible} مؤهّلين",
      clusterEditorLabel: "تجميع النص الحر بمفردات معلنة (سطر لكل مجموعة: اسم المجموعة: كلمة1، كلمة2)",
      clusterPlaceholder: "مثال: تكاليف: سعر، رسوم، غالي",
      applyClustersBtn: "تطبيق التجميعات",
      thOption: "الخيار / الفئة",
      thCount: "العدد",
      thDenom: "المقام (الصالح المؤهل)",
      thPercent: "النسبة %",
      barCountFmt: "{count} من أصل {denom} ({pct}%)",

      exportResponsesTitle: "تصدير الردود",
      exportResponsesSub: "دون بيانات شخصية أو صيغ تنفيذية.",
      searchLabel: "بحث",
      searchRespPlaceholder: "رقم تسلسلي (R-001) أو نص",
      dupFilterLabel: "التكرار",
      dupOnlyOption: "مكرّرة فقط",
      respShownCount: "{shown} من {total} رد",
      thSeq: "رقم تسلسلي",
      thIsDup: "مكرّر؟",
      yes: "نعم",
      no: "لا",
      noMatchingResp: "لا توجد ردود مطابقة.",
      prevPage: "السابق",
      nextPage: "التالي",
      pageOf: "صفحة {page} من {total}",

      sourcePrefix: "مصدر الأرقام:",
      sourceValue: "الملف المرفوع (غير متحقق ميدانياً)",
      step1Title: "سياق المبادرة",
      step1Sub: "البيانات الأساسية",
      step2Title: "الأدلة",
      step2Sub: "اختيار ومراجعة",
      step3Title: "المسودة والتنزيل",
      step3Sub: "تعديل وتصدير",
      pathHint: "سياق المبادرة ← الأدلة ← المسودة والتنزيل",

      lblInitiative: "اسم المبادرة",
      phInitiative: "اسم المبادرة",
      lblSector: "مجال الدعم",
      optSelectSector: "اختر المجال",
      lblSectorOther: "توضيح المجال",
      phSectorOther: "اكتب المجال",
      lblTarget: "الفئة المستهدفة",
      optSelectSectorFirst: "اختر المجال أولاً",
      optSelectTarget: "اختر الفئة",
      lblTargetOther: "توضيح الفئة",
      phTargetOther: "اكتب الفئة",
      lblGov: "المحافظة (يمكن اختيار أكثر من واحدة)",
      lblGovOther: "توضيح الموقع (اختياري)",
      phGovOther: "المنطقة أو الموقع",
      lblTeamNotes: "ملاحظات الفريق عن التحدي",
      phTeamNotes: "سياق الفريق (ليس نتيجة استبيان)",
      lblDonor: "تعليمات الجهة الداعمة (اختياري)",
      phDonor: "إن وُجدت شروط مكتوبة",
      requiredHint: "* حقل مطلوب",
      btnNextEvidence: "التالي: الأدلة ←",

      evidenceSub: "الترتيب: ملاءمة ← تغطية ← تكرار ← شدّة.",
      selectedCountFmt: "المختارة:",
      clearEvidenceBtn: "استبعاد الكل",
      phEvidenceSearch: "ابحث في الأسئلة أو الخيارات",
      showAllQuestions: "إظهار كل الأسئلة",
      insufficientBadge: "البيانات ما بتكفي",
      insufficientBody: "لا توجد بيانات صالحة ضمن هذا الدور في الملف المرفوع.",
      suggestedBadge: "مقترح",
      rankReasonPrefix: "سبب الترتيب:",
      shownOfTotal: "معروض {shown} من {total}",
      noMatchingEv: "لا توجد أدلة مطابقة. فعّل «إظهار كل الأسئلة».",
      btnPrev: "→ السابق",
      btnNextDraft: "التالي: المسودة ←",

      draftSub: "التصدير يأخذ آخر تعديل ويستبعد البيانات الشخصية.",
      regenBtn: "إعادة التوليد",
      downloadDraftLabel: "تنزيل المسودة:",
      copyMdBtn: "نسخ Markdown",
      txtExportLabel: "نص (.txt)",
      pdfAvailable: "PDF متاح عبر {engine}.",
      pdfUnavailable: "PDF غير متاح: ثبّت Microsoft Edge أو Google Chrome محلياً.",
      secProblem: "بيان المشكلة",
      secImportance: "ليش مهمة",
      secFactors: "العوائق أو العوامل المحتملة",
      secResponse: "الهدف والاستجابة المقترحة",
      secIndicator: "مؤشر نجاح مقترح",
      teamBadge: "يقرّره الفريق",
      refsTitle: "مراجع الأدلة",
      thRefRole: "الدور",
      thRefQ: "السؤال",
      thRefMetric: "المؤشر",
      thRefAnswers: "الإجابات",
      thRefPct: "النسبة",
      thRefCov: "التغطية",
      thRefReason: "سبب الترتيب",
      noRefsRow: "لم تُختر أدلة رقمية من الملف المرفوع.",
      btnBackStart: "العودة للبداية",
      downloadedFmt: "تم تنزيل .{fmt} من آخر تعديل.",
      copiedMd: "تم نسخ آخر تعديل (Markdown).",
      errExport: "تعذر تصدير المسودة بهذه الصيغة. أعد المحاولة.",
      errCopy: "تعذر تجهيز نص النسخ.",
      errMissingFields: "يرجى استكمال المدخلات الأساسية.",
      errGenDraft: "تعذر توليد المسودة.",
      footerText: "محلي بالكامل — مصدر الأرقام: الملف المرفوع.",
    },
    en: {
      appTitle: "Survey to Funding Proposal",
      appSubtitle: "Local — no external services",
      privacyPill: "Personal data excluded by default",
      langToggleAria: "Switch language to Arabic",
      langToggleLabel: "عربي",

      uploadHeadlineEmpty: "Upload Excel file (.xlsx)",
      uploadHeadlineFile: "File: {name}",
      uploadSubEmpty: "Drag and drop or click to choose.",
      uploadSubFile: "Choose another .xlsx file to replace it.",
      browseBtnEmpty: "Choose file",
      browseBtnFile: "Replace file",
      retryBtn: "Retry",
      statusInspecting: "Inspecting “{name}”...",
      statusRefreshing: "Refreshing preview...",
      statusAnalyzing: "Analyzing...",
      errOnlyXlsx: "Choose an .xlsx file only (save as Excel Workbook and retry).",
      errInspectGeneric: "Could not read file. Make sure it is a valid .xlsx workbook and retry.",
      errNetwork: "Cannot reach local server. Ensure the app is running and retry.",
      errAnalyzeSuffix: "Adjust the header row or column mapping and retry.",
      confirmReplace: "You have unsaved draft edits. Replace the file and clear the draft?",

      pendingBanner: "File “{name}” — awaiting analysis confirmation",
      schemaTitle: "Column Mapping",
      schemaSub: "Confirm the sheet, header row, and each column before analyzing.",
      collapseBtn: "Collapse",
      sheetLabel: "Sheet",
      headerRowLabel: "Header row",
      refreshPreviewBtn: "Refresh preview",
      previewRowsSummary: "Preview first rows",
      thColumn: "Column",
      thSample: "Sample",
      thType: "Type",
      thDelimiter: "Delimiter (multi)",
      thRole: "Role",
      thCondition: "Conditional (optional)",
      noCondition: "— None —",
      noDelim: "— Choose delimiter —",
      condValPlaceholder: "Condition value (e.g. Yes)",
      dataRowsEst: "Data rows: {count}",
      runAnalyzeBtn: "Apply & Analyze",
      noIdNotice: "No clear ID column detected; pick “Response ID” manually if present, otherwise duplicates cannot be checked.",
      sheetRowCount: "{name} ({count} rows)",

      statTotalLabel: "Responses",
      statTotalMeta: "Sheet “{sheet}” — header row {row}",
      statDupLabel: "Duplicate IDs",
      statDupUnavailable: "Unavailable",
      statDupNoIdMeta: "No reliable ID column",
      statDupHasRows: "{count} duplicate rows (kept)",
      statDupCleanMeta: "Based on confirmed ID column",
      alertsTitle: "Calculation Alerts",

      tabResults: "Results",
      tabResponses: "Responses",
      tabProposal: "Proposal Draft",
      tabProposalMeta: "3 steps",
      reopenSchemaBtn: "Edit columns",

      roleFilterLabel: "Role",
      questionFilterLabel: "Question",
      allOption: "All",
      noMatchingCols: "No columns match the current filter.",
      emptyValidAnswers: "No valid answers to display.",
      emptyOpenClusters: "Enter declared keywords above to view groupings.",
      answeredPill: "{valid} of {eligible} eligible answered",
      missingPill: "Missing: {count}",
      condBadge: "Conditional: {label}",
      smallSampleFull: "Small sample (<5) — do not generalize",
      smallSampleShort: "Small sample",
      noGeneralize: "Do not generalize",
      medianLabel: "Median:",
      meanSeverityFmt: "Mean severity: {mean}{scale}",
      meanOtherFmt: "Mean: {mean}{scale}",
      scaleOfFmt: " of {max}",
      respondedFmt: "Answered: {valid} of {eligible} eligible",
      clusterEditorLabel: "Group free text with declared keywords (one per line: Group: word1, word2)",
      clusterPlaceholder: "Example: Cost: price, fee, expensive",
      applyClustersBtn: "Apply groups",
      thOption: "Option / Category",
      thCount: "Count",
      thDenom: "Denominator (valid eligible)",
      thPercent: "Percent %",
      barCountFmt: "{count} of {denom} ({pct}%)",

      exportResponsesTitle: "Export Responses",
      exportResponsesSub: "Personal columns and executable formulas excluded.",
      searchLabel: "Search",
      searchRespPlaceholder: "Sequence ID (R-001) or text",
      dupFilterLabel: "Duplicates",
      dupOnlyOption: "Duplicates only",
      respShownCount: "{shown} of {total} responses",
      thSeq: "Seq ID",
      thIsDup: "Duplicate?",
      yes: "Yes",
      no: "No",
      noMatchingResp: "No matching responses.",
      prevPage: "Previous",
      nextPage: "Next",
      pageOf: "Page {page} of {total}",

      sourcePrefix: "Numbers source:",
      sourceValue: "Uploaded file (not field-verified)",
      step1Title: "Initiative Context",
      step1Sub: "Core details",
      step2Title: "Evidence",
      step2Sub: "Select & review",
      step3Title: "Draft & Export",
      step3Sub: "Edit & download",
      pathHint: "Initiative Context → Evidence → Draft & Export",

      lblInitiative: "Initiative name",
      phInitiative: "Initiative name",
      lblSector: "Support sector",
      optSelectSector: "Choose sector",
      lblSectorOther: "Specify sector",
      phSectorOther: "Enter sector",
      lblTarget: "Target group",
      optSelectSectorFirst: "Choose sector first",
      optSelectTarget: "Choose target group",
      lblTargetOther: "Specify target group",
      phTargetOther: "Enter target group",
      lblGov: "Governorate (multi-select allowed)",
      lblGovOther: "Location note (optional)",
      phGovOther: "Area or location",
      lblTeamNotes: "Team notes on the challenge",
      phTeamNotes: "Team context (not a survey finding)",
      lblDonor: "Donor instructions (optional)",
      phDonor: "Written requirements, if any",
      requiredHint: "* Required",
      btnNextEvidence: "Next: Evidence →",

      evidenceSub: "Ranked by: relevance → coverage → frequency → severity.",
      selectedCountFmt: "Selected:",
      clearEvidenceBtn: "Exclude all",
      phEvidenceSearch: "Search questions or options",
      showAllQuestions: "Show all questions",
      insufficientBadge: "Insufficient data",
      insufficientBody: "No valid data exists for this role in the uploaded file.",
      suggestedBadge: "Suggested",
      rankReasonPrefix: "Why ranked:",
      shownOfTotal: "Showing {shown} of {total}",
      noMatchingEv: "No matching evidence. Enable “Show all questions”.",
      btnPrev: "← Back",
      btnNextDraft: "Next: Draft →",

      draftSub: "Exports use your latest edits and exclude personal data.",
      regenBtn: "Regenerate",
      downloadDraftLabel: "Download draft:",
      copyMdBtn: "Copy Markdown",
      txtExportLabel: "Text (.txt)",
      pdfAvailable: "PDF ready via {engine}.",
      pdfUnavailable: "PDF unavailable: install Microsoft Edge or Google Chrome locally.",
      secProblem: "Problem Statement",
      secImportance: "Why It Matters",
      secFactors: "Barriers or Possible Factors",
      secResponse: "Proposed Goal & Response",
      secIndicator: "Proposed Success Indicator",
      teamBadge: "Team decision",
      refsTitle: "Evidence References",
      thRefRole: "Role",
      thRefQ: "Question",
      thRefMetric: "Metric",
      thRefAnswers: "Answers",
      thRefPct: "Percent",
      thRefCov: "Coverage",
      thRefReason: "Ranking note",
      noRefsRow: "No numeric evidence selected from the uploaded file.",
      btnBackStart: "Back to start",
      downloadedFmt: "Downloaded .{fmt} with latest edits.",
      copiedMd: "Copied latest edits (Markdown).",
      errExport: "Could not export draft in this format. Please retry.",
      errCopy: "Could not prepare Markdown copy.",
      errMissingFields: "Please complete the required fields.",
      errGenDraft: "Could not generate draft.",
      footerText: "Fully local — numbers source: uploaded file.",
    },
  };

  // ترجمة تسميات الواجهة فقط (القيمة الداخلية تبقى عربية لضمان عدم لمس منطق الخلفية أو المحتوى)
  const ROLE_EN = {
    need_gap: "Need / Gap",
    impact_severity: "Impact / Severity",
    barrier: "Barrier",
    priority_demand: "Priority / Demand",
    context_group: "Context / Group",
    personal: "Personal (excluded)",
    id: "Response ID",
    skip: "Excluded",
  };
  const TYPE_EN = {
    id: "Response ID",
    single: "Single choice",
    multi: "Multi-select",
    numeric: "Numeric / Scale",
    open: "Open text",
    personal: "Personal / Contact (excluded)",
    skip: "Skip / Excluded",
  };
  const DELIM_EN = {
    ";": "Semicolon ( ; )",
    "؛": "Arabic semicolon ( ؛ )",
    ";؛": "Both semicolons ( ; / ؛ )",
    "|": "Pipe ( | )",
    "\n": "New line",
    ",": "Comma ( , )",
    "،": "Arabic comma ( ، )",
  };
  const GOV_EN = {
    "دمشق": "Damascus",
    "ريف دمشق": "Rural Damascus",
    "حلب": "Aleppo",
    "حمص": "Homs",
    "حماة": "Hama",
    "اللاذقية": "Latakia",
    "طرطوس": "Tartus",
    "إدلب": "Idlib",
    "درعا": "Daraa",
    "السويداء": "As-Suwayda",
    "القنيطرة": "Quneitra",
    "دير الزور": "Deir ez-Zor",
    "الرقة": "Raqqa",
    "الحسكة": "Al-Hasakah",
    "أخرى / غير محددة": "Other / Unspecified",
  };
  const SECTOR_EN = {
    "التعليم والتدريب المهني والتقني": "Education & TVET",
    "الصحة والدعم النفسي": "Health & PSS",
    "سبل العيش والتمكين الاقتصادي": "Livelihoods & Economic Empowerment",
    "المياه والإصحاح والبيئة": "WASH & Environment",
    "الحماية والمشاركة المجتمعية": "Protection & Community Engagement",
    "التكنولوجيا والتحول الرقمي": "Technology & Digital Transformation",
    "الأمن الغذائي والمأوى": "Food Security & Shelter",
    "أخرى": "Other",
  };
  const TARGET_EN = {
    "طلبة مدارس": "School students",
    "طلبة جامعيون": "University students",
    "خريجون جدد": "Recent graduates",
    "شباب باحثون عن عمل": "Job-seeking youth",
    "معلمون ومدربون": "Teachers & trainers",
    "نساء وفتيات": "Women & girls",
    "أطفال": "Children",
    "نساء وحوامل": "Women & expectant mothers",
    "كبار السن": "Older adults",
    "ذوو الإعاقة": "Persons with disabilities",
    "كوادر صحية": "Health workers",
    "مجتمع محلي عام": "General local community",
    "شباب عاطلون عن العمل": "Unemployed youth",
    "أسر معيلة": "Caregiving households",
    "نساء معيلات أو رائدات أعمال": "Female breadwinners / entrepreneurs",
    "حرفيون وأصحاب مشاريع صغيرة": "Artisans & small business owners",
    "مزارعون ومنتجون محليون": "Farmers & local producers",
    "أسر في مناطق محدودة الخدمات": "Underserved households",
    "مدارس ومرافق تعليمية": "Schools & education facilities",
    "مراكز صحية": "Health centers",
    "مزارعون ومجتمعات ريفية": "Farmers & rural communities",
    "أطفال ويافعون": "Children & adolescents",
    "نازحون أو عائدون": "Displaced or returnees",
    "قادة ومبادرات مجتمعية": "Community leaders & initiatives",
    "شباب وطلاب": "Youth & students",
    "عاملون مستقلون": "Freelancers",
    "فرق ومؤسسات محلية": "Local teams & organizations",
    "مدربون تقنيون": "Tech trainers",
    "نساء في المجال التقني": "Women in tech",
    "أسر أشد احتياجاً": "Most vulnerable households",
    "نازحون داخلياً": "Internally displaced persons",
    "عائلات معيلة بأطفال": "Households with children",
    "كبار السن وذوو الإعاقة": "Older adults & PwD",
    "شباب": "Youth",
    "نساء": "Women",
    "أسر محلية": "Local households",
    "أخرى": "Other",
  };

  let currentLang = "ar";
  try {
    const saved = window.localStorage.getItem("survey_ui_lang");
    if (saved === "en" || saved === "ar") currentLang = saved;
  } catch {
    // ignore storage errors
  }

  function t(key, params = {}) {
    const dict = STRINGS[currentLang] || STRINGS.ar;
    let out = dict[key] ?? STRINGS.ar[key] ?? key;
    for (const [k, v] of Object.entries(params)) {
      out = out.replaceAll(`{${k}}`, String(v ?? ""));
    }
    return out;
  }

  function setLang(lang) {
    currentLang = lang === "en" ? "en" : "ar";
    document.documentElement.lang = currentLang;
    document.documentElement.dir = currentLang === "en" ? "ltr" : "rtl";
    document.title = t("appTitle");
    try {
      window.localStorage.setItem("survey_ui_lang", currentLang);
    } catch {
      // ignore storage errors
    }
  }

  function roleLabel(code, fallbackAr) {
    return currentLang === "en" ? (ROLE_EN[code] || fallbackAr || code) : (fallbackAr || code);
  }
  function typeLabel(code, fallbackAr) {
    return currentLang === "en" ? (TYPE_EN[code] || fallbackAr || code) : (fallbackAr || code);
  }
  function delimLabel(val, fallbackAr) {
    return currentLang === "en" ? (DELIM_EN[val] || fallbackAr || val) : (fallbackAr || val);
  }
  function govLabel(arVal) {
    return currentLang === "en" ? (GOV_EN[arVal] || arVal) : arVal;
  }
  function sectorLabel(arVal) {
    return currentLang === "en" ? (SECTOR_EN[arVal] || arVal) : arVal;
  }
  function targetLabel(arVal) {
    return currentLang === "en" ? (TARGET_EN[arVal] || arVal) : arVal;
  }

  function applyStaticDom() {
    document.querySelectorAll("[data-i18n]").forEach((el) => {
      const key = el.dataset.i18n;
      el.textContent = t(key);
    });
    document.querySelectorAll("[data-i18n-ph]").forEach((el) => {
      el.placeholder = t(el.dataset.i18nPh);
    });
    document.querySelectorAll("[data-i18n-aria]").forEach((el) => {
      el.setAttribute("aria-label", t(el.dataset.i18nAria));
    });
  }

  window.I18N = {
    getLang: () => currentLang,
    setLang,
    t,
    applyStaticDom,
    roleLabel,
    typeLabel,
    delimLabel,
    govLabel,
    sectorLabel,
    targetLabel,
  };
})();
