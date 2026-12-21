(() => {
  "use strict";

  const I = window.I18N;
  const ROLE_ORDER = ["need_gap", "impact_severity", "barrier", "priority_demand", "context_group"];
  const PAGE_SIZE = 25;

  let governoratesList = [];
  let sectorsMap = {};
  let pdfAvailable = false;
  let pdfEngine = "";

  let currentPreview = null;
  let currentReport = null;
  let responsesPage = 1;

  let currentWizardStep = 1;
  let evidenceItems = [];
  let selectedEvidenceMap = new Map();
  let lastDraftRefs = [];
  let lastDraftWarnings = [];
  let lastSufficiency = null;
  let isDraftDirty = false;
  let hasGeneratedDraft = false;

  // عناصر DOM
  const langToggleBtn = document.getElementById("langToggleBtn");
  const uploadZone = document.getElementById("uploadZone");
  const fileInput = document.getElementById("fileInput");
  const browseBtn = document.getElementById("browseBtn");
  const uploadHeadline = document.getElementById("uploadHeadline");
  const uploadSub = document.getElementById("uploadSub");
  const statusBar = document.getElementById("statusBar");
  const globalErrorBox = document.getElementById("globalErrorBox");
  const globalErrorText = document.getElementById("globalErrorText");
  const retryAnalyzeBtn = document.getElementById("retryAnalyzeBtn");
  const previewPendingBanner = document.getElementById("previewPendingBanner");

  const previewSection = document.getElementById("previewSection");
  const editSchemaBtn = document.getElementById("editSchemaBtn");
  const sheetSelect = document.getElementById("sheetSelect");
  const headerRowInput = document.getElementById("headerRowInput");
  const refreshPreviewBtn = document.getElementById("refreshPreviewBtn");
  const previewIdNotice = document.getElementById("previewIdNotice");
  const previewRowsTable = document.getElementById("previewRowsTable");
  const schemaTableBody = document.getElementById("schemaTableBody");
  const previewEstimate = document.getElementById("previewEstimate");
  const runAnalyzeBtn = document.getElementById("runAnalyzeBtn");

  const summarySection = document.getElementById("summarySection");
  const statTotal = document.getElementById("statTotal");
  const statTotalMeta = document.getElementById("statTotalMeta");
  const statDuplicates = document.getElementById("statDuplicates");
  const statDuplicatesMeta = document.getElementById("statDuplicatesMeta");
  const alertsSection = document.getElementById("alertsSection");

  const workspaceSection = document.getElementById("workspaceSection");
  const reopenSchemaBtn = document.getElementById("reopenSchemaBtn");
  const tabCountResults = document.getElementById("tabCountResults");
  const tabCountResponses = document.getElementById("tabCountResponses");

  const resultsRoleFilter = document.getElementById("resultsRoleFilter");
  const resultsQuestionSelect = document.getElementById("resultsQuestionSelect");
  const resultsContainer = document.getElementById("resultsContainer");

  const responseSearchInput = document.getElementById("responseSearchInput");
  const responseDupFilter = document.getElementById("responseDupFilter");
  const responsesShownCount = document.getElementById("responsesShownCount");
  const responsesPagination = document.getElementById("responsesPagination");
  const responsesTableHead = document.getElementById("responsesTableHead");
  const responsesTableBody = document.getElementById("responsesTableBody");

  const propStep1 = document.getElementById("propStep1");
  const propStep2 = document.getElementById("propStep2");
  const propStep3 = document.getElementById("propStep3");
  const propInitiative = document.getElementById("propInitiative");
  const propSector = document.getElementById("propSector");
  const propSectorOtherWrap = document.getElementById("propSectorOtherWrap");
  const propSectorOther = document.getElementById("propSectorOther");
  const propTarget = document.getElementById("propTarget");
  const propTargetOtherWrap = document.getElementById("propTargetOtherWrap");
  const propTargetOther = document.getElementById("propTargetOther");
  const govCheckboxGrid = document.getElementById("govCheckboxGrid");
  const govOtherWrap = document.getElementById("govOtherWrap");
  const propGovOther = document.getElementById("propGovOther");
  const propTeamNotes = document.getElementById("propTeamNotes");
  const propDonorInstructions = document.getElementById("propDonorInstructions");
  const propStep1Error = document.getElementById("propStep1Error");
  const step1NextBtn = document.getElementById("step1NextBtn");

  const selectedEvidenceCount = document.getElementById("selectedEvidenceCount");
  const clearEvidenceBtn = document.getElementById("clearEvidenceBtn");
  const sufficiencyAlerts = document.getElementById("sufficiencyAlerts");
  const evidenceSearchInput = document.getElementById("evidenceSearchInput");
  const showAllEvidenceToggle = document.getElementById("showAllEvidenceToggle");
  const evidenceGroupsContainer = document.getElementById("evidenceGroupsContainer");
  const propStep2Error = document.getElementById("propStep2Error");
  const step2PrevBtn = document.getElementById("step2PrevBtn");
  const generateDraftBtn = document.getElementById("generateDraftBtn");

  const regenerateDraftBtn = document.getElementById("regenerateDraftBtn");
  const draftWarningsBox = document.getElementById("draftWarningsBox");
  const pdfExportBtn = document.getElementById("pdfExportBtn");
  const pdfStatusHint = document.getElementById("pdfStatusHint");
  const copyDraftBtn = document.getElementById("copyDraftBtn");
  const draftActionStatus = document.getElementById("draftActionStatus");
  const propStep3Error = document.getElementById("propStep3Error");
  const editProblem = document.getElementById("editProblem");
  const editImportance = document.getElementById("editImportance");
  const editFactors = document.getElementById("editFactors");
  const editResponse = document.getElementById("editResponse");
  const editIndicator = document.getElementById("editIndicator");
  const draftRefsBody = document.getElementById("draftRefsBody");
  const step3PrevBtn = document.getElementById("step3PrevBtn");
  const step3StartBtn = document.getElementById("step3StartBtn");

  function esc(val) {
    return String(val ?? "")
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;")
      .replaceAll("'", "&#39;");
  }

  function showStatus(msg) {
    statusBar.textContent = msg || "";
    statusBar.hidden = !msg;
  }

  function showGlobalError(msg, allowRetry = false) {
    globalErrorText.textContent = msg || "";
    globalErrorBox.hidden = !msg;
    retryAnalyzeBtn.hidden = !(msg && allowRetry);
  }

  function setExportsEnabled(enabled) {
    document.querySelectorAll(".resp-exp-link").forEach((a) => {
      if (enabled) {
        a.removeAttribute("aria-disabled");
        a.style.pointerEvents = "";
        a.style.opacity = "";
      } else {
        a.setAttribute("aria-disabled", "true");
        a.style.pointerEvents = "none";
        a.style.opacity = "0.45";
      }
    });
    document.querySelectorAll(".draft-exp-btn").forEach((btn) => {
      if (btn.id === "pdfExportBtn") btn.disabled = !enabled || !pdfAvailable;
      else btn.disabled = !enabled;
    });
    copyDraftBtn.disabled = !enabled;
  }

  function renderFilterDropdowns() {
    const prevRole = resultsRoleFilter.value || "all";
    resultsRoleFilter.innerHTML =
      `<option value="all">${esc(I.t("allOption"))}</option>` +
      ROLE_ORDER.map((r) => `<option value="${r}">${esc(I.roleLabel(r, r))}</option>`).join("");
    // ترجمة التسميات العربية عند اللغة العربية
    if (I.getLang() === "ar") {
      const arRoleFallback = {
        need_gap: "حاجة أو نقص",
        impact_severity: "أثر أو شدة",
        barrier: "عائق",
        priority_demand: "أولوية / طلب",
        context_group: "سياق أو فئة",
      };
      resultsRoleFilter.innerHTML =
        `<option value="all">${esc(I.t("allOption"))}</option>` +
        ROLE_ORDER.map((r) => `<option value="${r}">${esc(arRoleFallback[r])}</option>`).join("");
    }
    resultsRoleFilter.value = prevRole;

    const prevDup = responseDupFilter.value || "all";
    responseDupFilter.innerHTML =
      `<option value="all">${esc(I.t("allOption"))}</option>` +
      `<option value="dup">${esc(I.t("dupOnlyOption"))}</option>`;
    responseDupFilter.value = prevDup;
  }

  function roleText(code, fallbackAr) {
    const arMap = {
      need_gap: "حاجة أو نقص",
      impact_severity: "أثر أو شدة",
      barrier: "عائق",
      priority_demand: "أولوية / طلب",
      context_group: "سياق أو فئة",
      personal: "بيانات شخصية مستبعدة",
      id: "معرّف الرد",
      skip: "غير داخل بالتحليل",
    };
    return I.roleLabel(code, fallbackAr || arMap[code] || code);
  }

  function populateLookups(preserveSelections = false) {
    const prevSector = preserveSelections ? propSector.value : "";
    const prevTarget = preserveSelections ? propTarget.value : "";
    const prevGovs = preserveSelections
      ? new Set(Array.from(govCheckboxGrid.querySelectorAll(".gov-cb:checked")).map((x) => x.value))
      : new Set();

    propSector.innerHTML =
      `<option value="">${esc(I.t("optSelectSector"))}</option>` +
      Object.keys(sectorsMap)
        .map((s) => `<option value="${esc(s)}">${esc(I.sectorLabel(s))}</option>`)
        .join("");
    propSector.value = prevSector;

    govCheckboxGrid.innerHTML = governoratesList
      .map(
        (g) => `
        <label class="gov-item">
          <input type="checkbox" class="gov-cb" value="${esc(g)}" ${prevGovs.has(g) ? "checked" : ""} />
          <span>${esc(I.govLabel(g))}</span>
        </label>`
      )
      .join("");

    govCheckboxGrid.querySelectorAll(".gov-cb").forEach((cb) => {
      cb.addEventListener("change", () => {
        const hasOther = Array.from(govCheckboxGrid.querySelectorAll(".gov-cb:checked")).some(
          (x) => x.value === "أخرى / غير محددة"
        );
        govOtherWrap.hidden = !hasOther;
      });
    });

    updateTargetOptions(prevTarget);
  }

  function updateTargetOptions(preserveTarget = "") {
    const sector = propSector.value;
    propSectorOtherWrap.hidden = sector !== "أخرى";
    if (!sector || !sectorsMap[sector]) {
      propTarget.innerHTML = `<option value="">${esc(I.t("optSelectSectorFirst"))}</option>`;
      propTarget.disabled = true;
      propTargetOtherWrap.hidden = true;
      return;
    }
    propTarget.disabled = false;
    propTarget.innerHTML =
      `<option value="">${esc(I.t("optSelectTarget"))}</option>` +
      sectorsMap[sector].map((t) => `<option value="${esc(t)}">${esc(I.targetLabel(t))}</option>`).join("");
    if (preserveTarget && sectorsMap[sector].includes(preserveTarget)) {
      propTarget.value = preserveTarget;
    }
    propTargetOtherWrap.hidden = propTarget.value !== "أخرى";
  }

  function updatePdfHint() {
    if (!pdfAvailable) {
      pdfExportBtn.disabled = true;
      pdfStatusHint.textContent = I.t("pdfUnavailable");
      pdfStatusHint.hidden = false;
    } else {
      pdfExportBtn.disabled = !currentReport;
      pdfStatusHint.textContent = I.t("pdfAvailable", { engine: pdfEngine });
      pdfStatusHint.hidden = false;
    }
  }

  function updateUploadHeader() {
    if (currentPreview) {
      uploadHeadline.textContent = I.t("uploadHeadlineFile", { name: currentPreview.filename });
      uploadSub.textContent = I.t("uploadSubFile");
      browseBtn.textContent = I.t("browseBtnFile");
      previewPendingBanner.textContent = I.t("pendingBanner", { name: currentPreview.filename });
    } else {
      uploadHeadline.textContent = I.t("uploadHeadlineEmpty");
      uploadSub.textContent = I.t("uploadSubEmpty");
      browseBtn.textContent = I.t("browseBtnEmpty");
    }
  }

  // حفظ واسترجاع اختيارات مطابقة الأعمدة عند تبديل اللغة دون مسحها
  function captureSchemaOverrides() {
    const map = {};
    schemaTableBody.querySelectorAll("tr[data-col-idx]").forEach((tr) => {
      const ci = tr.dataset.colIdx;
      map[ci] = {
        col_type: tr.querySelector(".col-type-sel").value,
        delimiter: tr.querySelector(".col-delim-sel").value,
        role: tr.querySelector(".col-role-sel").value,
        cond_parent: tr.querySelector(".col-cond-parent").value,
        cond_val: tr.querySelector(".col-cond-val").value,
      };
    });
    return map;
  }

  function applyLanguageToCurrentState() {
    I.applyStaticDom();
    renderFilterDropdowns();
    populateLookups(true);
    updatePdfHint();
    updateUploadHeader();

    if (currentPreview) {
      const savedSchema = captureSchemaOverrides();
      renderPreview(currentPreview, !previewSection.hidden, savedSchema);
    }
    if (currentReport) {
      renderReportSummaryAndMeta(currentReport);
      renderResultsTab();
      renderResponsesTab();
    }
    if (evidenceItems.length > 0 || currentWizardStep === 2) {
      renderSufficiencyBox();
      renderEvidenceGroups();
    }
    if (hasGeneratedDraft) {
      renderDraftRefsTable(lastDraftRefs);
    }
  }

  function resetAllUiState() {
    currentPreview = null;
    currentReport = null;
    evidenceItems = [];
    selectedEvidenceMap = new Map();
    lastDraftRefs = [];
    lastDraftWarnings = [];
    lastSufficiency = null;
    isDraftDirty = false;
    hasGeneratedDraft = false;
    responsesPage = 1;

    setExportsEnabled(false);
    updateUploadHeader();

    previewSection.hidden = true;
    previewPendingBanner.hidden = true;
    summarySection.hidden = true;
    alertsSection.hidden = true;
    alertsSection.innerHTML = "";
    workspaceSection.hidden = true;

    statTotal.textContent = "0";
    statTotalMeta.textContent = "";
    statDuplicates.textContent = "—";
    statDuplicatesMeta.textContent = "";
    tabCountResults.textContent = "0";
    tabCountResponses.textContent = "0";
    resultsContainer.innerHTML = "";
    resultsQuestionSelect.innerHTML = `<option value="all">${esc(I.t("allOption"))}</option>`;
    responsesTableHead.innerHTML = "";
    responsesTableBody.innerHTML = "";
    responsesShownCount.textContent = "";
    responsesPagination.innerHTML = "";
    evidenceGroupsContainer.innerHTML = "";
    sufficiencyAlerts.hidden = true;
    sufficiencyAlerts.innerHTML = "";
    draftWarningsBox.hidden = true;
    draftWarningsBox.innerHTML = "";

    clearDraftForm();
    goToWizardStep(1);
  }

  function clearDraftForm() {
    propInitiative.value = "";
    propSector.value = "";
    propSectorOther.value = "";
    updateTargetOptions();
    propTargetOther.value = "";
    propGovOther.value = "";
    govOtherWrap.hidden = true;
    govCheckboxGrid.querySelectorAll(".gov-cb").forEach((cb) => (cb.checked = false));
    propTeamNotes.value = "";
    propDonorInstructions.value = "";
    editProblem.value = "";
    editImportance.value = "";
    editFactors.value = "";
    editResponse.value = "";
    editIndicator.value = "";
    draftRefsBody.innerHTML = "";
    propStep1Error.hidden = true;
    propStep2Error.hidden = true;
    propStep3Error.hidden = true;
    draftActionStatus.hidden = true;
  }

  async function init() {
    I.setLang(I.getLang());
    I.applyStaticDom();
    renderFilterDropdowns();
    try {
      const hResp = await fetch("/api/health");
      if (hResp.ok) {
        const h = await hResp.json();
        governoratesList = h.governorates || [];
        sectorsMap = h.sectors || {};
        pdfAvailable = Boolean(h.pdf_available);
        pdfEngine = h.pdf_engine || "";
        populateLookups(false);
        updatePdfHint();
      }
      const sResp = await fetch("/api/state");
      if (sResp.ok) {
        const s = await sResp.json();
        setExportsEnabled(Boolean(s.report));
        if (s.preview) renderPreview(s.preview, !s.report);
        if (s.report) renderReport(s.report);
      }
    } catch {
      // silent init
    }
  }

  async function uploadAndInspect(file) {
    if (!file) return;
    if (isDraftDirty && currentReport) {
      if (!window.confirm(I.t("confirmReplace"))) return;
    }
    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      showGlobalError(I.t("errOnlyXlsx"));
      return;
    }
    showGlobalError("");
    resetAllUiState();
    showStatus(I.t("statusInspecting", { name: file.name }));
    try {
      const resp = await fetch("/api/inspect", {
        method: "POST",
        headers: { "Content-Type": "application/octet-stream", "X-Filename": encodeURIComponent(file.name) },
        body: file,
      });
      const data = await resp.json();
      showStatus("");
      if (!resp.ok || !data.ok) {
        showGlobalError(data.message || I.t("errInspectGeneric"));
        return;
      }
      renderPreview(data.preview, true);
    } catch {
      showStatus("");
      showGlobalError(I.t("errNetwork"));
    }
  }

  function renderPreview(preview, openPanel, overrides = null) {
    currentPreview = preview;
    updateUploadHeader();
    previewPendingBanner.hidden = Boolean(currentReport);

    sheetSelect.innerHTML = preview.sheets
      .map(
        (sh) =>
          `<option value="${esc(sh.name)}" ${sh.name === preview.selected_sheet ? "selected" : ""}>` +
          `${esc(I.t("sheetRowCount", { name: sh.name, count: sh.row_count }))}</option>`
      )
      .join("");
    headerRowInput.value = preview.selected_header_row;
    previewEstimate.textContent = I.t("dataRowsEst", { count: preview.estimated_data_rows });

    if (!preview.has_reliable_id_suggestion) {
      previewIdNotice.textContent = I.t("noIdNotice");
      previewIdNotice.hidden = false;
    } else {
      previewIdNotice.hidden = true;
    }

    previewRowsTable.innerHTML =
      "<tbody>" +
      preview.preview_rows
        .map((r) => {
          const isHdr = r.row_num === preview.selected_header_row;
          return `<tr style="${isHdr ? "background:var(--primary-soft);font-weight:700;" : ""}">
            <td class="num-col">${r.row_num}</td>
            ${r.cells.map((c) => `<td>${esc(c)}</td>`).join("")}
          </tr>`;
        })
        .join("") +
      "</tbody>";

    const typeEntries = Object.entries(preview.column_types);
    const roleEntries = Object.entries(preview.analytical_roles);
    const delimOpts = preview.delimiter_options;
    const allColsOpts =
      `<option value="">${esc(I.t("noCondition"))}</option>` +
      preview.columns.map((c) => `<option value="${c.col_index}">${esc(c.header)}</option>`).join("");

    schemaTableBody.innerHTML = preview.columns
      .map((c) => {
        const ov = overrides && overrides[String(c.col_index)];
        const selType = ov ? ov.col_type : c.suggested_type;
        const selRole = ov ? ov.role : c.suggested_role;
        const selDelim = ov ? ov.delimiter : (c.suggested_delimiter === "\n" ? "\\n" : c.suggested_delimiter);
        const selCondP = ov ? ov.cond_parent : "";
        const selCondV = ov ? ov.cond_val : "";

        const typeHtml = typeEntries
          .map(([k, v]) => `<option value="${esc(k)}" ${selType === k ? "selected" : ""}>${esc(I.typeLabel(k, v))}</option>`)
          .join("");
        const roleHtml = roleEntries
          .map(([k, v]) => `<option value="${esc(k)}" ${selRole === k ? "selected" : ""}>${esc(roleText(k, v))}</option>`)
          .join("");
        const delimHtml =
          `<option value="">${esc(I.t("noDelim"))}</option>` +
          delimOpts
            .map((d) => {
              const val = d.value === "\n" ? "\\n" : d.value;
              return `<option value="${esc(val)}" ${selDelim === val ? "selected" : ""}>${esc(I.delimLabel(d.value, d.label))}</option>`;
            })
            .join("");
        const samples = (c.sample_values || []).join(" · ") || "—";

        return `
          <tr data-col-idx="${c.col_index}">
            <td class="schema-cell-title">
              <strong>${esc(c.col_letter)} — ${esc(c.header)}</strong>
              <span class="schema-reason">${esc(c.suggestion_reason)}</span>
            </td>
            <td class="schema-sample">${esc(samples)}</td>
            <td><select class="schema-select col-type-sel">${typeHtml}</select></td>
            <td><select class="schema-select col-delim-sel" ${selType === "multi" ? "" : "disabled"}>${delimHtml}</select></td>
            <td><select class="schema-select col-role-sel">${roleHtml}</select></td>
            <td>
              <div class="cond-box">
                <select class="schema-select col-cond-parent">${allColsOpts}</select>
                <input type="text" class="schema-input col-cond-val" placeholder="${esc(I.t("condValPlaceholder"))}" value="${esc(selCondV)}" />
              </div>
            </td>
          </tr>`;
      })
      .join("");

    schemaTableBody.querySelectorAll("tr").forEach((tr) => {
      const ov = overrides && overrides[tr.dataset.colIdx];
      if (ov && ov.cond_parent !== "") tr.querySelector(".col-cond-parent").value = ov.cond_parent;
      const typeSel = tr.querySelector(".col-type-sel");
      const delimSel = tr.querySelector(".col-delim-sel");
      const roleSel = tr.querySelector(".col-role-sel");
      typeSel.addEventListener("change", () => {
        delimSel.disabled = typeSel.value !== "multi";
        if (typeSel.value === "personal") roleSel.value = "personal";
        else if (typeSel.value === "id") roleSel.value = "id";
        else if (typeSel.value === "skip") roleSel.value = "skip";
      });
    });

    previewSection.hidden = !openPanel;
    editSchemaBtn.hidden = !currentReport;
  }

  async function refreshPreview() {
    showGlobalError("");
    showStatus(I.t("statusRefreshing"));
    try {
      const resp = await fetch("/api/inspect-sheet", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          sheet_name: sheetSelect.value,
          header_row: Number(headerRowInput.value) || null,
        }),
      });
      const data = await resp.json();
      showStatus("");
      if (!resp.ok || !data.ok) {
        showGlobalError(data.message || I.t("errInspectGeneric"));
        return;
      }
      currentReport = null;
      setExportsEnabled(false);
      summarySection.hidden = true;
      alertsSection.hidden = true;
      workspaceSection.hidden = true;
      resultsContainer.innerHTML = "";
      responsesTableHead.innerHTML = "";
      responsesTableBody.innerHTML = "";
      renderPreview(data.preview, true);
    } catch {
      showStatus("");
      showGlobalError(I.t("errNetwork"));
    }
  }

  async function runAnalyze() {
    if (!currentPreview) return;
    showGlobalError("");
    const columns = Array.from(schemaTableBody.querySelectorAll("tr")).map((tr) => {
      const ci = Number(tr.dataset.colIdx);
      const colMeta = currentPreview.columns.find((x) => x.col_index === ci);
      const delimRaw = tr.querySelector(".col-delim-sel").value;
      const condParent = tr.querySelector(".col-cond-parent").value;
      return {
        col_index: ci,
        header: colMeta ? colMeta.header : "",
        col_type: tr.querySelector(".col-type-sel").value,
        delimiter: delimRaw === "\\n" ? "\n" : delimRaw,
        role: tr.querySelector(".col-role-sel").value,
        condition_col_index: condParent === "" ? null : Number(condParent),
        condition_value: tr.querySelector(".col-cond-val").value.trim(),
      };
    });

    showStatus(I.t("statusAnalyzing"));
    try {
      const resp = await fetch("/api/analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          sheet_name: currentPreview.selected_sheet,
          header_row: Number(headerRowInput.value) || currentPreview.selected_header_row,
          columns,
        }),
      });
      const data = await resp.json();
      showStatus("");
      if (!resp.ok || !data.ok) {
        currentReport = null;
        setExportsEnabled(false);
        summarySection.hidden = true;
        alertsSection.hidden = true;
        workspaceSection.hidden = true;
        resultsContainer.innerHTML = "";
        responsesTableHead.innerHTML = "";
        responsesTableBody.innerHTML = "";
        showGlobalError(`${data.message || ""} ${I.t("errAnalyzeSuffix")}`.trim(), true);
        return;
      }
      selectedEvidenceMap = new Map();
      evidenceItems = [];
      lastDraftRefs = [];
      hasGeneratedDraft = false;
      isDraftDirty = false;
      clearDraftForm();
      goToWizardStep(1);
      previewSection.hidden = true;
      previewPendingBanner.hidden = true;
      renderReport(data.report);
    } catch {
      showStatus("");
      currentReport = null;
      setExportsEnabled(false);
      summarySection.hidden = true;
      alertsSection.hidden = true;
      workspaceSection.hidden = true;
      showGlobalError(I.t("errNetwork"), true);
    }
  }

  function renderReportSummaryAndMeta(report) {
    const s = report.summary;
    statTotal.textContent = s.total_responses;
    statTotalMeta.textContent = I.t("statTotalMeta", {
      sheet: report.meta.sheet_name,
      row: report.meta.header_row,
    });

    if (s.has_reliable_id) {
      statDuplicates.textContent = s.duplicate_id_groups;
      statDuplicatesMeta.textContent =
        s.duplicate_id_groups > 0
          ? I.t("statDupHasRows", { count: s.duplicate_affected_rows })
          : I.t("statDupCleanMeta");
    } else {
      statDuplicates.textContent = I.t("statDupUnavailable");
      statDuplicatesMeta.textContent = I.t("statDupNoIdMeta");
    }

    if (report.alerts && report.alerts.length > 0) {
      alertsSection.innerHTML =
        `<strong>${esc(I.t("alertsTitle"))}</strong><ul>` +
        report.alerts.map((a) => `<li>${esc(a)}</li>`).join("") +
        `</ul>`;
      alertsSection.hidden = false;
    } else {
      alertsSection.hidden = true;
    }

    tabCountResults.textContent = report.questions.length;
    tabCountResponses.textContent = s.total_responses;

    const prevQ = resultsQuestionSelect.value || "all";
    resultsQuestionSelect.innerHTML =
      `<option value="all">${esc(I.t("allOption"))}</option>` +
      report.questions
        .map((q) => `<option value="${esc(q.key)}">${esc(q.header)} (${esc(roleText(q.role, q.role_label))})</option>`)
        .join("");
    resultsQuestionSelect.value = prevQ;
  }

  function renderReport(report) {
    currentReport = report;
    renderReportSummaryAndMeta(report);
    summarySection.hidden = false;
    workspaceSection.hidden = false;
    setExportsEnabled(true);
    renderResultsTab();
    renderResponsesTab();
  }

  function renderResultsTab() {
    if (!currentReport) return;
    const roleFilter = resultsRoleFilter.value;
    const qFilter = resultsQuestionSelect.value;

    const list = currentReport.questions.filter((q) => {
      if (roleFilter !== "all" && q.role !== roleFilter) return false;
      if (qFilter !== "all" && q.key !== qFilter) return false;
      return true;
    });

    if (list.length === 0) {
      resultsContainer.innerHTML = `<div class="card empty-state">${esc(I.t("noMatchingCols"))}</div>`;
      return;
    }

    resultsContainer.innerHTML = list
      .map((q) => {
        const condBadge = q.has_condition
          ? `<span class="pill pill-info">${esc(I.t("condBadge", { label: q.condition_label }))}</span>`
          : "";
        const smallBadge = q.small_sample
          ? `<span class="pill pill-warn">${esc(I.t("smallSampleFull"))}</span>`
          : "";
        const meanHtml =
          q.col_type === "numeric" && q.extra.mean !== undefined
            ? (() => {
                const scale = q.extra.scale_max ? I.t("scaleOfFmt", { max: q.extra.scale_max }) : "";
                const mLbl =
                  q.role === "impact_severity"
                    ? I.t("meanSeverityFmt", { mean: q.extra.mean, scale })
                    : I.t("meanOtherFmt", { mean: q.extra.mean, scale });
                return (
                  `<span class="pill pill-ok"><strong>${esc(mLbl)}</strong></span>` +
                  `<span class="pill pill-info"><strong>${esc(I.t("respondedFmt", { valid: q.valid_count, eligible: q.eligible_count }))}</strong></span>` +
                  `<span class="pill">${esc(I.t("medianLabel"))} <strong>${q.extra.median}</strong></span>`
                );
              })()
            : "";

        let clusterHtml = "";
        if (q.col_type === "open") {
          const existingText = Object.entries(q.extra.declared_clusters || {})
            .map(([k, kws]) => `${k}: ${kws.join("، ")}`)
            .join("\n");
          clusterHtml = `
            <div class="cluster-editor">
              <label>${esc(I.t("clusterEditorLabel"))}</label>
              <textarea class="cluster-input" data-ci="${q.col_index}" rows="2" placeholder="${esc(I.t("clusterPlaceholder"))}">${esc(existingText)}</textarea>
              <button type="button" class="btn btn-secondary btn-sm apply-cluster-btn" data-ci="${q.col_index}">${esc(I.t("applyClustersBtn"))}</button>
            </div>`;
        }

        let chartAndTable = "";
        if (!q.rows || q.rows.length === 0) {
          chartAndTable = `<div class="empty-state">${esc(q.col_type === "open" ? I.t("emptyOpenClusters") : I.t("emptyValidAnswers"))}</div>`;
        } else {
          const maxPct = Math.max(...q.rows.map((r) => r.percent), 1);
          const bars = q.rows
            .map((r) => {
              const w = r.count > 0 ? Math.max((r.percent / maxPct) * 100, 1.5) : 0;
              return `
                <div class="bar-row">
                  <div class="bar-label">${esc(r.label)}${r.small_sample ? ` <span class="pill pill-warn">${esc(I.t("smallSampleShort"))}</span>` : ""}</div>
                  <div class="bar-track" aria-hidden="true"><div class="bar-fill ${r.small_sample ? "small-bar" : ""}" style="width:${w.toFixed(1)}%"></div></div>
                  <div class="bar-value">${esc(I.t("barCountFmt", { count: r.count, denom: q.denominator, pct: r.percent.toFixed(1) }))}</div>
                </div>`;
            })
            .join("");

          const tRows = q.rows
            .map(
              (r) => `
              <tr>
                <td>${esc(r.label)}${r.small_sample ? ` <span class="pill pill-warn">${esc(I.t("noGeneralize"))}</span>` : ""}</td>
                <td class="num-col">${r.count}</td>
                <td class="num-col">${q.denominator}</td>
                <td class="num-col">${r.percent.toFixed(1)}%</td>
              </tr>`
            )
            .join("");

          chartAndTable = `
            <div class="chart-block">${bars}</div>
            <div class="table-scroll" tabindex="0">
              <table class="data-table compact">
                <thead>
                  <tr><th>${esc(I.t("thOption"))}</th><th>${esc(I.t("thCount"))}</th><th>${esc(I.t("thDenom"))}</th><th>${esc(I.t("thPercent"))}</th></tr>
                </thead>
                <tbody>${tRows}</tbody>
              </table>
            </div>`;
        }

        return `
          <article class="card question-card anim-enter">
            <div class="q-header">
              <h3>${esc(q.header)}</h3>
              <div class="q-chips">
                <span class="role-chip">${esc(roleText(q.role, q.role_label))}</span>
                <span class="pill">${esc(I.typeLabel(q.col_type, q.col_type_label))}</span>
              </div>
            </div>
            <div class="q-stats-row">
              <span class="pill pill-ok"><strong>${esc(I.t("answeredPill", { valid: q.valid_count, eligible: q.eligible_count }))}</strong></span>
              <span class="pill ${q.missing_count > 0 ? "pill-warn" : ""}">${esc(I.t("missingPill", { count: q.missing_count }))}</span>
              ${condBadge}${smallBadge}${meanHtml}
            </div>
            ${q.note ? `<div class="q-note">${esc(q.note)}</div>` : ""}
            ${clusterHtml}
            ${chartAndTable}
          </article>`;
      })
      .join("");

    resultsContainer.querySelectorAll(".apply-cluster-btn").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const ci = Number(btn.dataset.ci);
        const ta = resultsContainer.querySelector(`.cluster-input[data-ci="${ci}"]`);
        const resp = await fetch("/api/recluster-open", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ col_index: ci, clusters: ta ? ta.value : "" }),
        });
        const data = await resp.json();
        if (resp.ok && data.ok) renderReport(data.report);
      });
    });
  }

  function renderResponsesTab() {
    if (!currentReport) return;
    const term = responseSearchInput.value.trim().toLowerCase();
    const dupOnly = responseDupFilter.value === "dup";
    const cols = currentReport.analytical_columns;

    const filtered = currentReport.records.filter((rec) => {
      if (dupOnly && !rec.is_duplicate) return false;
      if (!term) return true;
      if (rec.seq_id.toLowerCase().includes(term)) return true;
      return cols.some((c) => String(rec.values[c.key] || "").toLowerCase().includes(term));
    });

    const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
    if (responsesPage > totalPages) responsesPage = totalPages;
    const slice = filtered.slice((responsesPage - 1) * PAGE_SIZE, responsesPage * PAGE_SIZE);

    responsesShownCount.textContent = I.t("respShownCount", { shown: slice.length, total: filtered.length });

    responsesTableHead.innerHTML =
      `<tr><th>${esc(I.t("thSeq"))}</th>` +
      cols.map((c) => `<th>${esc(c.header)}</th>`).join("") +
      (currentReport.summary.has_reliable_id ? `<th>${esc(I.t("thIsDup"))}</th>` : "") +
      "</tr>";

    responsesTableBody.innerHTML = slice.length
      ? slice
          .map(
            (rec) =>
              `<tr><td class="num-col"><strong>${esc(rec.seq_id)}</strong></td>` +
              cols.map((c) => `<td>${esc(rec.values[c.key] || "—")}</td>`).join("") +
              (currentReport.summary.has_reliable_id
                ? `<td>${rec.is_duplicate ? `<span class="pill pill-warn">${esc(I.t("yes"))}</span>` : esc(I.t("no"))}</td>`
                : "") +
              "</tr>"
          )
          .join("")
      : `<tr><td colspan="${cols.length + 2}" class="empty-state">${esc(I.t("noMatchingResp"))}</td></tr>`;

    responsesPagination.innerHTML = "";
    if (totalPages > 1) {
      const prev = document.createElement("button");
      prev.className = "btn btn-secondary btn-sm";
      prev.textContent = I.t("prevPage");
      prev.disabled = responsesPage <= 1;
      prev.addEventListener("click", () => {
        responsesPage -= 1;
        renderResponsesTab();
      });
      const info = document.createElement("span");
      info.textContent = I.t("pageOf", { page: responsesPage, total: totalPages });
      const next = document.createElement("button");
      next.className = "btn btn-secondary btn-sm";
      next.textContent = I.t("nextPage");
      next.disabled = responsesPage >= totalPages;
      next.addEventListener("click", () => {
        responsesPage += 1;
        renderResponsesTab();
      });
      responsesPagination.append(prev, info, next);
    }
  }

  function getProposalContextPayload() {
    const govs = Array.from(govCheckboxGrid.querySelectorAll(".gov-cb:checked")).map((cb) => cb.value);
    return {
      initiative_name: propInitiative.value.trim(),
      governorates: govs,
      governorate_other: propGovOther.value.trim(),
      sector: propSector.value,
      sector_other: propSectorOther.value.trim(),
      target_group: propTarget.value,
      target_other: propTargetOther.value.trim(),
      team_notes: propTeamNotes.value.trim(),
      donor_instructions: propDonorInstructions.value.trim(),
    };
  }

  function goToWizardStep(stepNum) {
    currentWizardStep = stepNum;
    [propStep1, propStep2, propStep3].forEach((pane, idx) => {
      const show = idx + 1 === stepNum;
      pane.hidden = !show;
      if (show) {
        pane.classList.remove("anim-enter");
        void pane.offsetWidth;
        pane.classList.add("anim-enter");
      }
    });
    document.querySelectorAll(".wizard-step").forEach((btn) => {
      const n = Number(btn.dataset.step);
      btn.classList.toggle("active", n === stepNum);
      btn.classList.toggle("done", n < stepNum || (n === 3 && hasGeneratedDraft && stepNum !== 3));
      if (n === stepNum) btn.setAttribute("aria-current", "step");
      else btn.removeAttribute("aria-current");
    });
  }

  function renderSufficiencyBox() {
    if (!lastSufficiency) {
      sufficiencyAlerts.hidden = true;
      return;
    }
    const msgs = [];
    if (!lastSufficiency.has_impact_severity) msgs.push(lastSufficiency.impact_message);
    if (!lastSufficiency.has_barrier) msgs.push(lastSufficiency.barrier_message);
    if (!lastSufficiency.has_need_gap) msgs.push(lastSufficiency.need_message);
    if (msgs.length > 0) {
      sufficiencyAlerts.innerHTML = msgs.map((m) => `<div>• ${esc(m)}</div>`).join("");
      sufficiencyAlerts.hidden = false;
    } else {
      sufficiencyAlerts.hidden = true;
    }
  }

  async function requestEvidenceSuggestions() {
    propStep1Error.hidden = true;
    propStep2Error.hidden = true;
    const resp = await fetch("/api/proposal/suggest-evidence", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(getProposalContextPayload()),
    });
    const data = await resp.json();
    if (!resp.ok || !data.ok) {
      const missing = (data.missing_inputs || []).map((m) => `<li>${esc(m)}</li>`).join("");
      propStep1Error.innerHTML =
        `<strong>${esc(data.message || I.t("errMissingFields"))}</strong>` +
        (missing ? `<ul style="margin:6px 0 0;padding-inline-start:18px;">${missing}</ul>` : "");
      propStep1Error.hidden = false;
      return false;
    }
    const sug = data.suggestion;
    evidenceItems = sug.items || [];
    lastSufficiency = sug.sufficiency || null;
    selectedEvidenceMap = new Map();
    evidenceItems.forEach((it) => {
      if (it.suggested) selectedEvidenceMap.set(it.id, it.default_section);
    });
    renderSufficiencyBox();
    renderEvidenceGroups();
    goToWizardStep(2);
    return true;
  }

  function renderEvidenceGroups() {
    selectedEvidenceCount.textContent = selectedEvidenceMap.size;
    const term = (evidenceSearchInput.value || "").trim().toLowerCase();
    const showAll = showAllEvidenceToggle.checked;

    const groupsHtml = ROLE_ORDER.map((rk) => {
      const gItems = evidenceItems.filter((it) => {
        if (it.role !== rk) return false;
        const okTerm =
          !term ||
          it.header.toLowerCase().includes(term) ||
          it.option.toLowerCase().includes(term) ||
          it.ranking_reason.toLowerCase().includes(term);
        if (!okTerm) return false;
        if (!showAll && !term && !it.suggested && !selectedEvidenceMap.has(it.id)) return false;
        return true;
      });
      const totalInRole = evidenceItems.filter((it) => it.role === rk).length;
      if (totalInRole === 0) {
        if (rk === "impact_severity" || rk === "barrier") {
          return `
            <div class="ev-group">
              <div class="ev-group-head"><h3>${esc(roleText(rk))}</h3><span class="pill pill-warn">${esc(I.t("insufficientBadge"))}</span></div>
              <div class="ev-group-body"><p class="ev-reason">${esc(I.t("insufficientBody"))}</p></div>
            </div>`;
        }
        return "";
      }
      if (gItems.length === 0) return "";

      const cards = gItems
        .map((it) => {
          const checked = selectedEvidenceMap.has(it.id);
          const metaPills = it.is_numeric_summary
            ? `<span class="pill pill-ok"><strong>${esc(it.mean_label)}</strong></span><span class="pill pill-info">${esc(it.responded_label)}</span>`
            : `<span class="pill pill-info">${esc(I.t("barCountFmt", { count: it.count, denom: it.denominator, pct: it.percent.toFixed(1) }))}</span>`;
          return `
            <div class="ev-card ${checked ? "selected" : ""}">
              <div class="ev-card-top">
                <label class="ev-card-check">
                  <input type="checkbox" class="ev-cb" data-id="${esc(it.id)}" data-sec="${esc(it.default_section)}" ${checked ? "checked" : ""} />
                  <span><strong>${esc(it.header)}</strong> — ${esc(it.option)}</span>
                </label>
                <div class="ev-card-meta">
                  ${metaPills}
                  ${it.suggested ? `<span class="pill pill-ok">${esc(I.t("suggestedBadge"))}</span>` : ""}
                  ${it.small_sample ? `<span class="pill pill-warn">${esc(I.t("smallSampleShort"))}</span>` : ""}
                </div>
              </div>
              <p class="ev-reason">${esc(I.t("rankReasonPrefix"))} ${esc(it.ranking_reason)}</p>
            </div>`;
        })
        .join("");

      return `
        <div class="ev-group">
          <div class="ev-group-head">
            <h3>${esc(roleText(rk))}</h3>
            <span class="pill">${esc(I.t("shownOfTotal", { shown: gItems.length, total: totalInRole }))}</span>
          </div>
          <div class="ev-group-body">${cards}</div>
        </div>`;
    }).join("");

    evidenceGroupsContainer.innerHTML = groupsHtml || `<div class="empty-state">${esc(I.t("noMatchingEv"))}</div>`;

    evidenceGroupsContainer.querySelectorAll(".ev-cb").forEach((cb) => {
      cb.addEventListener("change", () => {
        if (cb.checked) selectedEvidenceMap.set(cb.dataset.id, cb.dataset.sec);
        else selectedEvidenceMap.delete(cb.dataset.id);
        renderEvidenceGroups();
      });
    });
  }

  function buildFullDraftPayload(includeEdits) {
    const selectedEvidence = [];
    for (const [id, section] of selectedEvidenceMap.entries()) {
      selectedEvidence.push({ id, section });
    }
    const payload = { ...getProposalContextPayload(), selected_evidence: selectedEvidence };
    if (includeEdits) {
      payload.sections = {
        problem: editProblem.value.trim(),
        importance: editImportance.value.trim(),
        factors: editFactors.value.trim(),
        response: editResponse.value.trim(),
        indicator: editIndicator.value.trim(),
      };
    }
    return payload;
  }

  function renderDraftRefsTable(refs) {
    if (refs && refs.length > 0) {
      draftRefsBody.innerHTML = refs
        .map((r) => {
          if (r.is_numeric_summary) {
            return `
              <tr>
                <td>${esc(roleText(r.role, r.role_label))}</td>
                <td>${esc(r.header)}</td>
                <td>${esc(r.mean_label)} (${esc(I.t("medianLabel"))} ${esc(r.median)}، ${esc(r.min)}–${esc(r.max)})</td>
                <td class="num-col">${esc(r.responded_label)}</td>
                <td class="num-col">—</td>
                <td class="num-col">${esc(r.responded_label)}</td>
                <td>${esc(r.ranking_reason)}</td>
              </tr>`;
          }
          return `
            <tr>
              <td>${esc(roleText(r.role, r.role_label))}</td>
              <td>${esc(r.header)}</td>
              <td>${esc(r.option)}</td>
              <td class="num-col">${r.count}/${r.denominator}</td>
              <td class="num-col">${r.percent.toFixed(1)}%</td>
              <td class="num-col">${r.coverage_pct.toFixed(1)}%</td>
              <td>${esc(r.ranking_reason)}</td>
            </tr>`;
        })
        .join("");
    } else {
      draftRefsBody.innerHTML = `<tr><td colspan="7" class="empty-state">${esc(I.t("noRefsRow"))}</td></tr>`;
    }
  }

  async function generateDraft() {
    propStep2Error.hidden = true;
    propStep3Error.hidden = true;
    draftActionStatus.hidden = true;
    const resp = await fetch("/api/proposal/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(buildFullDraftPayload(false)),
    });
    const data = await resp.json();
    if (!resp.ok || !data.ok) {
      propStep2Error.textContent = data.message || I.t("errGenDraft");
      propStep2Error.hidden = false;
      return;
    }
    const d = data.draft;
    editProblem.value = d.sections.problem;
    editImportance.value = d.sections.importance;
    editFactors.value = d.sections.factors;
    editResponse.value = d.sections.response;
    editIndicator.value = d.sections.indicator;
    lastDraftRefs = d.references || [];
    lastDraftWarnings = d.warnings || [];
    hasGeneratedDraft = true;
    isDraftDirty = false;

    if (lastDraftWarnings.length > 0) {
      draftWarningsBox.innerHTML = lastDraftWarnings.map((w) => `<div>• ${esc(w)}</div>`).join("");
      draftWarningsBox.hidden = false;
    } else {
      draftWarningsBox.hidden = true;
    }
    renderDraftRefsTable(lastDraftRefs);
    goToWizardStep(3);
  }

  async function exportDraft(fmt) {
    propStep3Error.hidden = true;
    draftActionStatus.hidden = true;
    try {
      const resp = await fetch(`/api/proposal/export/${fmt}`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(buildFullDraftPayload(true)),
      });
      if (!resp.ok) {
        const err = await resp.json().catch(() => ({}));
        throw new Error(err.message || I.t("errExport"));
      }
      const blob = await resp.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `مسودة_المقترح.${fmt}`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      draftActionStatus.textContent = I.t("downloadedFmt", { fmt });
      draftActionStatus.hidden = false;
    } catch (err) {
      propStep3Error.textContent = err.message;
      propStep3Error.hidden = false;
    }
  }

  // ==================== ربط الأحداث ====================
  langToggleBtn.addEventListener("click", () => {
    const next = I.getLang() === "ar" ? "en" : "ar";
    I.setLang(next);
    applyLanguageToCurrentState();
  });

  browseBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    fileInput.click();
  });
  uploadZone.addEventListener("click", () => fileInput.click());
  uploadZone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      fileInput.click();
    }
  });
  fileInput.addEventListener("change", () => {
    if (fileInput.files && fileInput.files[0]) {
      uploadAndInspect(fileInput.files[0]);
      fileInput.value = "";
    }
  });
  ["dragenter", "dragover"].forEach((ev) =>
    uploadZone.addEventListener(ev, (e) => {
      e.preventDefault();
      uploadZone.classList.add("drag-over");
    })
  );
  ["dragleave", "drop"].forEach((ev) =>
    uploadZone.addEventListener(ev, (e) => {
      e.preventDefault();
      uploadZone.classList.remove("drag-over");
    })
  );
  uploadZone.addEventListener("drop", (e) => {
    const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (f) uploadAndInspect(f);
  });

  refreshPreviewBtn.addEventListener("click", refreshPreview);
  sheetSelect.addEventListener("change", () => {
    headerRowInput.value = "";
    refreshPreview();
  });
  runAnalyzeBtn.addEventListener("click", runAnalyze);
  retryAnalyzeBtn.addEventListener("click", runAnalyze);
  reopenSchemaBtn.addEventListener("click", () => {
    previewSection.hidden = false;
    editSchemaBtn.hidden = false;
    previewSection.scrollIntoView({ behavior: "smooth" });
  });
  editSchemaBtn.addEventListener("click", () => {
    previewSection.hidden = true;
  });

  document.querySelectorAll(".tab").forEach((btn) => {
    btn.addEventListener("click", () => {
      const target = btn.dataset.tab;
      document.querySelectorAll(".tab").forEach((b) => {
        const active = b.dataset.tab === target;
        b.classList.toggle("active", active);
        b.setAttribute("aria-selected", active ? "true" : "false");
      });
      document.querySelectorAll(".tab-panel").forEach((p) => {
        const show = p.id === `panel-${target}`;
        p.hidden = !show;
        p.classList.toggle("active", show);
      });
    });
  });

  resultsRoleFilter.addEventListener("change", renderResultsTab);
  resultsQuestionSelect.addEventListener("change", renderResultsTab);
  responseSearchInput.addEventListener("input", () => {
    responsesPage = 1;
    renderResponsesTab();
  });
  responseDupFilter.addEventListener("change", () => {
    responsesPage = 1;
    renderResponsesTab();
  });

  propSector.addEventListener("change", () => updateTargetOptions(""));
  propTarget.addEventListener("change", () => {
    propTargetOtherWrap.hidden = propTarget.value !== "أخرى";
  });

  step1NextBtn.addEventListener("click", requestEvidenceSuggestions);
  step2PrevBtn.addEventListener("click", () => goToWizardStep(1));
  generateDraftBtn.addEventListener("click", generateDraft);
  regenerateDraftBtn.addEventListener("click", generateDraft);
  step3PrevBtn.addEventListener("click", () => goToWizardStep(2));
  step3StartBtn.addEventListener("click", () => goToWizardStep(1));

  document.querySelectorAll(".wizard-step").forEach((btn) => {
    btn.addEventListener("click", () => {
      const target = Number(btn.dataset.step);
      if (target === 1) goToWizardStep(1);
      else if (target === 2) requestEvidenceSuggestions();
      else if (target === 3 && hasGeneratedDraft) goToWizardStep(3);
    });
  });

  clearEvidenceBtn.addEventListener("click", () => {
    selectedEvidenceMap.clear();
    renderEvidenceGroups();
  });
  evidenceSearchInput.addEventListener("input", renderEvidenceGroups);
  showAllEvidenceToggle.addEventListener("change", renderEvidenceGroups);

  [editProblem, editImportance, editFactors, editResponse, editIndicator].forEach((el) => {
    el.addEventListener("input", () => {
      isDraftDirty = true;
    });
  });

  document.querySelectorAll(".draft-exp-btn").forEach((btn) => {
    btn.addEventListener("click", () => exportDraft(btn.dataset.fmt));
  });

  copyDraftBtn.addEventListener("click", async () => {
    propStep3Error.hidden = true;
    draftActionStatus.hidden = true;
    try {
      const resp = await fetch("/api/proposal/export/md", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(buildFullDraftPayload(true)),
      });
      if (!resp.ok) throw new Error(I.t("errCopy"));
      await navigator.clipboard.writeText(await resp.text());
      draftActionStatus.textContent = I.t("copiedMd");
      draftActionStatus.hidden = false;
    } catch (err) {
      propStep3Error.textContent = err.message;
      propStep3Error.hidden = false;
    }
  });

  init();
})();
