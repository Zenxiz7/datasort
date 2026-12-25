/* =========================================================
   DataSort — Smart Document & Data Organizer
   100% Client-Side (CSV, XLSX, PDF, DOCX, TXT, JSON)
   Supports Automatic Mode + Custom Pre-Clean Mode
   ========================================================= */

(() => {
  "use strict";

  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      "https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js";
  }

  // ---------- State ----------
  const state = {
    files: [],
    categoryMode: "auto", // "auto" | "custom"
    customRules: [],
    cleanedRows: [],
    allColumns: [],
    audit: null,
    activeFilter: "ALL",
    searchQuery: "",
    charts: { category: null, quality: null },
  };

  const $ = (id) => document.getElementById(id);

  const els = {
    themeToggle: $("themeToggle"),
    dropZone: $("dropZone"),
    fileInput: $("fileInput"),
    loadSampleBtn: $("loadSampleBtn"),
    resetAllBtn: $("resetAllBtn"),
    fileCountSummary: $("fileCountSummary"),
    uploadedFilesWrap: $("uploadedFilesWrap"),
    uploadedFilesGrid: $("uploadedFilesGrid"),
    modeAutoBtn: $("modeAutoBtn"),
    modeCustomBtn: $("modeCustomBtn"),
    autoModePanel: $("autoModePanel"),
    autoModeSummary: $("autoModeSummary"),
    quickAutoCleanBtn: $("quickAutoCleanBtn"),
    customModePanel: $("customModePanel"),
    customRuleForm: $("customRuleForm"),
    ruleCategory: $("ruleCategory"),
    ruleField: $("ruleField"),
    ruleOperator: $("ruleOperator"),
    ruleKeywords: $("ruleKeywords"),
    ruleColor: $("ruleColor"),
    ruleCountBadge: $("ruleCountBadge"),
    liveMatchPreview: $("liveMatchPreview"),
    rulesList: $("rulesList"),
    runCleanBtn: $("runCleanBtn"),
    optDedupe: $("optDedupe"),
    optTrim: $("optTrim"),
    optCase: $("optCase"),
    optValidateEmail: $("optValidateEmail"),
    optDropEmpty: $("optDropEmpty"),
    resultsDashboard: $("resultsDashboard"),
    kpiTotal: $("kpiTotal"),
    kpiFilesSub: $("kpiFilesSub"),
    kpiDupes: $("kpiDupes"),
    kpiCategorized: $("kpiCategorized"),
    kpiCatSub: $("kpiCatSub"),
    kpiHealth: $("kpiHealth"),
    kpiIssuesSub: $("kpiIssuesSub"),
    tableSearch: $("tableSearch"),
    categoryFilterPills: $("categoryFilterPills"),
    tableHead: $("tableHead"),
    tableBody: $("tableBody"),
    tableFooterNote: $("tableFooterNote"),
    exportCsvBtn: $("exportCsvBtn"),
    exportXlsxBtn: $("exportXlsxBtn"),
    copySummaryBtn: $("copySummaryBtn"),
    yearSpan: $("yearSpan"),
    toast: $("toast"),
  };

  // ---------- Init ----------
  document.addEventListener("DOMContentLoaded", () => {
    if (els.yearSpan) els.yearSpan.textContent = new Date().getFullYear();
    initTheme();
    initDropZone();
    initCategoryMode();
    initRuleBuilder();
    initCleaningAndExport();
    refreshIcons();
  });

  function refreshIcons() {
    if (window.lucide) {
      window.lucide.createIcons();
    }
  }

  let toastTimer = null;
  function showToast(msg) {
    if (!els.toast) return;
    els.toast.textContent = msg;
    els.toast.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      els.toast.hidden = true;
    }, 3000);
  }

  // ---------- Theme Toggle (Dark Crimson Default + Light Toggle) ----------
  function initTheme() {
    const saved = localStorage.getItem("datasort_theme_v2");
    const theme = saved === "light" ? "light" : "dark";
    document.documentElement.setAttribute("data-theme", theme);

    els.themeToggle?.addEventListener("click", () => {
      const current = document.documentElement.getAttribute("data-theme");
      const next = current === "dark" ? "light" : "dark";
      document.documentElement.setAttribute("data-theme", next);
      localStorage.setItem("datasort_theme_v2", next);
      if (state.audit) renderCharts();
    });
  }

  // ---------- Stepper ----------
  function updateStepper(activeStep) {
    document.querySelectorAll("[data-step-indicator]").forEach((el) => {
      const stepNum = Number(el.getAttribute("data-step-indicator"));
      el.classList.remove("active", "completed");
      if (stepNum < activeStep) el.classList.add("completed");
      if (stepNum === activeStep) el.classList.add("active");
    });
  }

  // ---------- Step 2 Mode Switcher (Automatic vs Custom) ----------
  function initCategoryMode() {
    els.modeAutoBtn?.addEventListener("click", () => setCategoryMode("auto"));
    els.modeCustomBtn?.addEventListener("click", () => setCategoryMode("custom"));
    els.quickAutoCleanBtn?.addEventListener("click", () => {
      setCategoryMode("auto", true);
      runCleanAndAudit();
    });
  }

  function setCategoryMode(mode, silent = false) {
    state.categoryMode = mode;
    const isAuto = mode === "auto";

    els.modeAutoBtn?.classList.toggle("active", isAuto);
    els.modeCustomBtn?.classList.toggle("active", !isAuto);
    els.modeAutoBtn?.setAttribute("aria-pressed", String(isAuto));
    els.modeCustomBtn?.setAttribute("aria-pressed", String(!isAuto));

    if (els.autoModePanel) els.autoModePanel.hidden = !isAuto;
    if (els.customModePanel) els.customModePanel.hidden = isAuto;

    updateAutoModeSummary();
    if (!silent) {
      showToast(isAuto ? "Automatic categorization enabled" : "Custom category rules enabled");
    }
  }

  function updateAutoModeSummary() {
    const total = getAllRawRecords().length;
    if (!els.autoModeSummary) return;
    if (!total) {
      els.autoModeSummary.innerHTML =
        `Drop files in Step 1, then click <strong>Clean Automatically Now</strong> to auto-sort categories, remove duplicates, and fix formatting in one click.`;
    } else {
      const autoSet = new Set(state.files.map((f) => f.autoCategory));
      els.autoModeSummary.innerHTML =
        `<strong>${total} records</strong> ready across <strong>${state.files.length} file${state.files.length === 1 ? "" : "s"}</strong> (auto-detected: ${Array.from(autoSet).map(escapeHtml).join(", ")}). Click to clean immediately!`;
    }
  }

  function syncCleanButtons() {
    const hasFiles = state.files.length > 0;
    if (els.runCleanBtn) els.runCleanBtn.disabled = !hasFiles;
    if (els.quickAutoCleanBtn) els.quickAutoCleanBtn.disabled = !hasFiles;
    updateAutoModeSummary();
  }

  // ---------- Step 1: Universal Multi-File Parsing ----------
  function initDropZone() {
    const dz = els.dropZone;
    if (!dz) return;

    dz.addEventListener("click", () => els.fileInput.click());
    dz.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        els.fileInput.click();
      }
    });

    ["dragenter", "dragover"].forEach((evt) => {
      dz.addEventListener(evt, (e) => {
        e.preventDefault();
        dz.classList.add("drag-over");
      });
    });

    ["dragleave", "drop"].forEach((evt) => {
      dz.addEventListener(evt, (e) => {
        e.preventDefault();
        dz.classList.remove("drag-over");
      });
    });

    dz.addEventListener("drop", (e) => {
      const files = Array.from(e.dataTransfer?.files || []);
      if (files.length) handleFiles(files);
    });

    els.fileInput?.addEventListener("change", (e) => {
      const files = Array.from(e.target.files || []);
      if (files.length) handleFiles(files);
      els.fileInput.value = "";
    });

    els.loadSampleBtn?.addEventListener("click", loadSampleFiles);
    els.resetAllBtn?.addEventListener("click", () => resetWorkspace(false));
  }

  async function handleFiles(fileList) {
    let added = 0;
    for (const file of fileList) {
      const ext = getExtension(file.name);
      try {
        const parsed = await parseSingleFile(file, ext);
        if (parsed) {
          state.files.push(parsed);
          added++;
        }
      } catch (err) {
        console.error("Failed to parse file:", file.name, err);
        showToast(`Could not read ${file.name}: ${err.message || "Unsupported file"}`);
      }
    }

    if (added > 0) {
      rebuildColumnDropdown();
      renderUploadedFiles();
      renderRulesList();
      syncCleanButtons();
      updateStepper(2);
      showToast(`Loaded & auto-categorized ${added} file${added > 1 ? "s" : ""}`);
    }
  }

  function getExtension(filename) {
    const parts = filename.toLowerCase().split(".");
    return parts.length > 1 ? parts.pop() : "txt";
  }

  async function parseSingleFile(file, ext) {
    const id = "f_" + Math.random().toString(36).slice(2, 9);

    if (ext === "csv" || ext === "tsv") {
      const text = await file.text();
      const result = window.Papa.parse(text, { header: true, skipEmptyLines: false });
      const rows = (result.data || []).map((row) => ({ ...row, _sourceFile: file.name }));
      const sampleText = Object.keys(rows[0] || {}).join(" ") + " " + JSON.stringify(rows.slice(0, 5));
      const auto = classifyContent(file.name, sampleText, "spreadsheet");
      return {
        id,
        name: file.name,
        ext: ext.toUpperCase(),
        size: formatBytes(file.size),
        kind: "spreadsheet",
        autoCategory: auto.label,
        autoColor: auto.color,
        recordCount: rows.length,
        records: rows,
      };
    }

    if (ext === "xlsx" || ext === "xls") {
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type: "array" });
      const firstSheet = wb.SheetNames[0];
      const rows = window.XLSX.utils
        .sheet_to_json(wb.Sheets[firstSheet], { defval: "" })
        .map((row) => ({ ...row, _sourceFile: file.name }));
      const sampleText = Object.keys(rows[0] || {}).join(" ") + " " + JSON.stringify(rows.slice(0, 5));
      const auto = classifyContent(file.name, sampleText, "spreadsheet");
      return {
        id,
        name: file.name,
        ext: ext.toUpperCase(),
        size: formatBytes(file.size),
        kind: "spreadsheet",
        autoCategory: auto.label,
        autoColor: auto.color,
        recordCount: rows.length,
        records: rows,
      };
    }

    if (ext === "json") {
      const text = await file.text();
      const parsed = JSON.parse(text);
      const arr = Array.isArray(parsed) ? parsed : [parsed];
      const rows = arr.map((item) =>
        typeof item === "object" && item !== null
          ? { ...item, _sourceFile: file.name }
          : { Value: String(item), _sourceFile: file.name }
      );
      const auto = classifyContent(file.name, text.slice(0, 1500), "spreadsheet");
      return {
        id,
        name: file.name,
        ext: "JSON",
        size: formatBytes(file.size),
        kind: "spreadsheet",
        autoCategory: auto.label,
        autoColor: auto.color,
        recordCount: rows.length,
        records: rows,
      };
    }

    // Documents: PDF, DOCX, TXT
    let extractedText = "";
    if (ext === "pdf") {
      extractedText = await extractPdfText(file);
    } else if (ext === "docx") {
      const buf = await file.arrayBuffer();
      const res = await window.mammoth.extractRawText({ arrayBuffer: buf });
      extractedText = res.value || "";
    } else {
      extractedText = await file.text();
    }

    const cleanText = extractedText.replace(/\s+/g, " ").trim();
    const auto = classifyContent(file.name, cleanText, "document");
    const foundEmails = cleanText.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g) || [];
    const foundAmounts = cleanText.match(/(?:USD|\$|PHP|₱)\s?[\d,]+(?:\.\d{2})?/i);

    const docRecord = {
      Name: file.name.replace(/\.[^.]+$/, "").replace(/[_-]+/g, " "),
      Email: foundEmails[0] || "",
      Type: auto.label,
      Amount: foundAmounts ? foundAmounts[0] : "",
      Notes: cleanText.slice(0, 260) + (cleanText.length > 260 ? "…" : ""),
      _fullText: cleanText,
      _sourceFile: file.name,
    };

    return {
      id,
      name: file.name,
      ext: ext.toUpperCase(),
      size: formatBytes(file.size),
      kind: "document",
      autoCategory: auto.label,
      autoColor: auto.color,
      recordCount: 1,
      wordCount: cleanText ? cleanText.split(/\s+/).length : 0,
      records: [docRecord],
    };
  }

  async function extractPdfText(file) {
    if (!window.pdfjsLib) {
      throw new Error("PDF reader failed to load.");
    }
    const buf = await file.arrayBuffer();
    const pdf = await window.pdfjsLib.getDocument({ data: buf }).promise;
    const chunks = [];
    const maxPages = Math.min(pdf.numPages, 20);
    for (let i = 1; i <= maxPages; i++) {
      const page = await pdf.getPage(i);
      const content = await page.getTextContent();
      chunks.push(content.items.map((it) => it.str).join(" "));
    }
    return chunks.join("\n");
  }

  function classifyContent(filename, text, kind) {
    const hay = (filename + " " + text).toLowerCase();
    if (/(invoice|receipt|subtotal|total due|billing|expense|payment|tax|php|usd|\$\d)/.test(hay)) {
      return { label: "Finance / Invoice", color: "amber" };
    }
    if (/(lead|prospect|ceo|founder|linkedin|email|phone|company|crm|contact)/.test(hay)) {
      return { label: "Contacts", color: "crimson" };
    }
    if (/(meeting|minutes|agenda|action items|notes|checklist|standup|sync)/.test(hay)) {
      return { label: "Notes / Docs", color: "blue" };
    }
    if (/(contract|agreement|nda|confidential|policy|terms|signature)/.test(hay)) {
      return { label: "Legal / Policy", color: "violet" };
    }
    if (/(inventory|sku|product|stock|price|order|shipping)/.test(hay)) {
      return { label: "Orders / Inventory", color: "emerald" };
    }
    return kind === "spreadsheet"
      ? { label: "Spreadsheet", color: "slate" }
      : { label: "Document", color: "slate" };
  }

  // Row-level automatic categorization when in Automatic Mode
  function autoClassifyRow(row, fallbackCategory, fallbackColor) {
    const text = Object.entries(row)
      .filter(([k]) => !k.startsWith("_") || k === "_fullText" || k === "_sourceFile")
      .map(([, v]) => String(v ?? ""))
      .join(" ")
      .toLowerCase();

    if (/(invoice|receipt|billing|subscription|total due|overdue|payment)/.test(text)) {
      return { label: "Finance / Invoice", color: "amber" };
    }
    if (/(ceo|founder|director|vp|owner|chief|president)/.test(text)) {
      return { label: "Decision Maker", color: "crimson" };
    }
    if (/(meeting|agenda|action items|sync|minutes|notes)/.test(text)) {
      return { label: "Notes / Docs", color: "blue" };
    }
    if (/(urgent|asap|priority)/.test(text)) {
      return { label: "Priority", color: "rose" };
    }
    if (/(order|inventory|sku|shipping|store)/.test(text)) {
      return { label: "Orders / Commerce", color: "emerald" };
    }
    return { label: fallbackCategory || "General", color: fallbackColor || "slate" };
  }

  function formatBytes(bytes) {
    if (!bytes && bytes !== 0) return "Sample";
    if (bytes < 1024) return bytes + " B";
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
    return (bytes / (1024 * 1024)).toFixed(1) + " MB";
  }

  function renderUploadedFiles() {
    const totalRecords = getAllRawRecords().length;
    if (!state.files.length) {
      els.uploadedFilesWrap.hidden = true;
      els.fileCountSummary.textContent = "No files loaded yet";
      syncCleanButtons();
      return;
    }

    els.uploadedFilesWrap.hidden = false;
    els.fileCountSummary.textContent = `${state.files.length} file${state.files.length > 1 ? "s" : ""} • ${totalRecords} records`;

    els.uploadedFilesGrid.innerHTML = state.files
      .map(
        (f) => `
      <div class="file-card">
        <div class="file-card-top">
          <div class="file-name">${escapeHtml(f.name)}</div>
          <button type="button" class="file-remove-btn" data-remove-file="${f.id}" title="Remove file">&times;</button>
        </div>
        <div class="file-meta">
          <span class="badge badge-neutral">${escapeHtml(f.ext)}</span>
          <span class="tag tag-${f.autoColor}">${escapeHtml(f.autoCategory)}</span>
        </div>
        <div class="file-meta">
          <span>${f.kind === "spreadsheet" ? `${f.recordCount} rows` : `${f.wordCount || 0} words`}</span>
          <span>&bull;</span>
          <span>${escapeHtml(f.size)}</span>
        </div>
      </div>`
      )
      .join("");

    els.uploadedFilesGrid.querySelectorAll("[data-remove-file]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.getAttribute("data-remove-file");
        state.files = state.files.filter((f) => f.id !== id);
        rebuildColumnDropdown();
        renderUploadedFiles();
        renderRulesList();
        syncCleanButtons();
        if (!state.files.length) {
          els.resultsDashboard.hidden = true;
          updateStepper(1);
        }
      });
    });
  }

  function getAllRawRecords() {
    const list = [];
    for (const f of state.files) {
      for (const r of f.records) {
        list.push({ ...r, _autoFileCategory: f.autoCategory, _autoFileColor: f.autoColor });
      }
    }
    return list;
  }

  function rebuildColumnDropdown() {
    const colSet = new Set();
    for (const f of state.files) {
      for (const r of f.records) {
        Object.keys(r).forEach((k) => {
          if (!k.startsWith("_")) colSet.add(k);
        });
      }
    }
    state.allColumns = Array.from(colSet);
    const current = els.ruleField.value;
    els.ruleField.innerHTML =
      `<option value="__ALL__">All Fields / Full Content</option>` +
      state.allColumns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    if (state.allColumns.includes(current)) {
      els.ruleField.value = current;
    }
  }

  // ---------- Step 2: Custom Rule Builder ----------
  function initRuleBuilder() {
    els.customRuleForm?.addEventListener("submit", (e) => {
      e.preventDefault();
      const category = els.ruleCategory.value.trim();
      const field = els.ruleField.value;
      const operator = els.ruleOperator.value;
      const value = els.ruleKeywords.value.trim();
      const color = els.ruleColor.value;

      if (!category || !value) return;

      state.customRules.push({
        id: "r_" + Math.random().toString(36).slice(2, 9),
        category,
        field,
        operator,
        value,
        color,
      });

      els.ruleCategory.value = "";
      els.ruleKeywords.value = "";
      renderRulesList();
      showToast(`Added custom category "${category}"`);
    });

    document.querySelectorAll("[data-preset]").forEach((btn) => {
      btn.addEventListener("click", () => applyPreset(btn.getAttribute("data-preset")));
    });
  }

  function applyPreset(presetKey) {
    const presets = {
      contacts: [
        { category: "Key Contact", field: "__ALL__", operator: "contains", value: "CEO, Founder, Director, VP, Owner", color: "crimson" },
        { category: "Priority", field: "__ALL__", operator: "contains", value: "urgent, asap, priority, call", color: "amber" },
        { category: "High Value", field: "Amount", operator: "gt", value: "3000", color: "emerald" },
      ],
      finance: [
        { category: "Software / SaaS", field: "__ALL__", operator: "contains", value: "cloud, software, subscription, notion, slack, zoom", color: "blue" },
        { category: "Invoice / Bill", field: "__ALL__", operator: "contains", value: "invoice, due, billing, overdue, payment", color: "amber" },
      ],
      docs: [
        { category: "Finance", field: "__ALL__", operator: "contains", value: "invoice, receipt, billing, total due, usd, php", color: "amber" },
        { category: "Meeting Notes", field: "__ALL__", operator: "contains", value: "meeting, action items, agenda, follow-up, sync", color: "blue" },
        { category: "Directory", field: "__ALL__", operator: "contains", value: "contact, founder, manager, company", color: "crimson" },
      ],
      emailType: [
        { category: "Personal Email", field: "Email", operator: "contains", value: "gmail.com, yahoo.com, hotmail.com", color: "amber" },
        { category: "Work Email", field: "Email", operator: "not_contains", value: "gmail.com, yahoo.com, hotmail.com", color: "crimson" },
      ],
    };

    const chosen = presets[presetKey] || [];
    chosen.forEach((rule) => {
      const targetField =
        rule.field === "__ALL__" || state.allColumns.includes(rule.field) ? rule.field : "__ALL__";
      state.customRules.push({
        id: "r_" + Math.random().toString(36).slice(2, 9),
        ...rule,
        field: targetField,
      });
    });

    renderRulesList();
    showToast("Preset rules added");
  }

  function evaluateRuleOnRecord(rule, record) {
    const rawVal =
      rule.field === "__ALL__"
        ? Object.entries(record)
            .filter(([k]) => !k.startsWith("_") || k === "_fullText" || k === "_sourceFile")
            .map(([, v]) => String(v ?? ""))
            .join(" ")
        : String(record[rule.field] ?? "");

    const hay = rawVal.toLowerCase().trim();
    const keywords = rule.value
      .split(",")
      .map((s) => s.trim().toLowerCase())
      .filter(Boolean);

    if (rule.operator === "contains") {
      return keywords.some((kw) => hay.includes(kw));
    }
    if (rule.operator === "not_contains") {
      return hay.length > 0 && keywords.every((kw) => !hay.includes(kw));
    }
    if (rule.operator === "equals") {
      return keywords.some((kw) => hay === kw);
    }
    if (rule.operator === "gt" || rule.operator === "lt") {
      const num = parseFloat(rawVal.replace(/[^0-9.-]/g, ""));
      const target = parseFloat(rule.value.replace(/[^0-9.-]/g, ""));
      if (Number.isNaN(num) || Number.isNaN(target)) return false;
      return rule.operator === "gt" ? num > target : num < target;
    }
    return false;
  }

  function renderRulesList() {
    els.ruleCountBadge.textContent = String(state.customRules.length);
    const rawRecords = getAllRawRecords();

    if (!state.customRules.length) {
      els.rulesList.innerHTML =
        `<div class="empty-inline">No custom categories yet. Type one above or click a preset.</div>`;
      els.liveMatchPreview.textContent = rawRecords.length
        ? `${rawRecords.length} records loaded — add rules or switch to Automatic`
        : "Add a rule above or pick a preset";
      return;
    }

    const matchedSet = new Set();
    const opLabels = {
      contains: "contains",
      not_contains: "excludes",
      gt: ">",
      lt: "<",
      equals: "=",
    };

    els.rulesList.innerHTML = state.customRules
      .map((rule) => {
        let count = 0;
        rawRecords.forEach((rec, idx) => {
          if (evaluateRuleOnRecord(rule, rec)) {
            count++;
            matchedSet.add(idx);
          }
        });
        const fieldLabel = rule.field === "__ALL__" ? "All fields" : rule.field;
        return `
        <div class="rule-chip">
          <span class="tag tag-${rule.color}">${escapeHtml(rule.category)}</span>
          <span class="rule-chip-meta">${escapeHtml(fieldLabel)} ${opLabels[rule.operator]} "${escapeHtml(rule.value)}"</span>
          <span class="rule-match-count">${count} match${count === 1 ? "" : "es"}</span>
          <button type="button" class="rule-del-btn" data-del-rule="${rule.id}" title="Remove rule">&times;</button>
        </div>`;
      })
      .join("");

    els.liveMatchPreview.textContent = rawRecords.length
      ? `Live preview: ${matchedSet.size} of ${rawRecords.length} records match your custom categories`
      : `${state.customRules.length} rule${state.customRules.length > 1 ? "s" : ""} ready — drop files in Step 1`;

    els.rulesList.querySelectorAll("[data-del-rule]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.getAttribute("data-del-rule");
        state.customRules = state.customRules.filter((r) => r.id !== id);
        renderRulesList();
      });
    });
  }

  // ---------- Step 3: Clean, Audit & Export ----------
  function initCleaningAndExport() {
    els.runCleanBtn?.addEventListener("click", runCleanAndAudit);
    els.tableSearch?.addEventListener("input", (e) => {
      state.searchQuery = e.target.value.toLowerCase();
      renderDataTable();
    });
    els.exportCsvBtn?.addEventListener("click", exportCleanCsv);
    els.exportXlsxBtn?.addEventListener("click", exportCleanXlsx);
    els.copySummaryBtn?.addEventListener("click", copySummaryReport);
  }

  function runCleanAndAudit() {
    const rawRecords = getAllRawRecords();
    if (!rawRecords.length) {
      showToast("Drop at least one file (or load sample files) first.");
      return;
    }

    const doDedupe = els.optDedupe.checked;
    const doTrim = els.optTrim.checked;
    const doCase = els.optCase.checked;
    const doValidate = els.optValidateEmail.checked;
    const doDropEmpty = els.optDropEmpty.checked;
    const useCustom = state.categoryMode === "custom" && state.customRules.length > 0;

    const seenKeys = new Set();
    let dupesRemoved = 0;
    let emptyDropped = 0;
    let fixedCount = 0;
    let flaggedCount = 0;
    let categorizedCount = 0;
    const categoryCounts = {};
    const cleaned = [];

    for (const raw of rawRecords) {
      const row = {};
      let rowChanged = false;
      let nonEmptyFields = 0;
      const issues = [];

      for (const col of state.allColumns) {
        let val = raw[col] === undefined || raw[col] === null ? "" : String(raw[col]);
        const orig = val;

        if (doTrim) {
          val = val.replace(/\s+/g, " ").trim();
        }

        if (val.length > 0) nonEmptyFields++;

        if (doCase && val.length > 0) {
          const colLow = col.toLowerCase();
          if (colLow.includes("email")) {
            val = val.toLowerCase();
          } else if (colLow.includes("name") || colLow.includes("city") || colLow.includes("company")) {
            val = toTitleCase(val);
          }
        }

        if (val !== orig) rowChanged = true;
        row[col] = val;
      }

      if (doDropEmpty && nonEmptyFields === 0) {
        emptyDropped++;
        continue;
      }

      // Categorize based on selected mode (Automatic vs Custom)
      let finalCategory = raw._autoFileCategory || "General";
      let finalColor = raw._autoFileColor || "slate";

      if (useCustom) {
        const matchedRule = state.customRules.find((rule) =>
          evaluateRuleOnRecord(rule, { ...row, _fullText: raw._fullText || "", _sourceFile: raw._sourceFile })
        );
        if (matchedRule) {
          finalCategory = matchedRule.category;
          finalColor = matchedRule.color;
        }
      } else {
        const autoRow = autoClassifyRow(
          { ...row, _fullText: raw._fullText || "", _sourceFile: raw._sourceFile },
          raw._autoFileCategory,
          raw._autoFileColor
        );
        finalCategory = autoRow.label;
        finalColor = autoRow.color;
      }

      categorizedCount++;

      if (doDedupe) {
        const emailCol = state.allColumns.find((c) => c.toLowerCase().includes("email"));
        const emailVal = emailCol ? (row[emailCol] || "").toLowerCase() : "";
        const dedupeKey = emailVal && emailVal.includes("@")
          ? "email:" + emailVal
          : "row:" + state.allColumns.map((c) => (row[c] || "").toLowerCase()).join("|");

        if (seenKeys.has(dedupeKey)) {
          dupesRemoved++;
          continue;
        }
        seenKeys.add(dedupeKey);
      }

      if (doValidate) {
        const emailCol = state.allColumns.find((c) => c.toLowerCase().includes("email"));
        if (emailCol) {
          const em = row[emailCol];
          if (em && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(em)) {
            issues.push("Invalid email");
          } else if (!em && raw._autoFileCategory === "Contacts") {
            issues.push("Missing email");
          }
        }
        const nameCol = state.allColumns.find((c) => c.toLowerCase().includes("name"));
        if (nameCol && !row[nameCol]) {
          issues.push("Missing name");
        }
      }

      let status = "Clean";
      if (issues.length > 0) {
        status = "Needs Review";
        flaggedCount++;
      } else if (rowChanged) {
        status = "Fixed";
        fixedCount++;
      }

      categoryCounts[finalCategory] = (categoryCounts[finalCategory] || 0) + 1;

      cleaned.push({
        Category: finalCategory,
        _catColor: finalColor,
        Status: status,
        _issues: issues.join(", "),
        Source_File: raw._sourceFile || "",
        ...row,
      });
    }

    const totalClean = cleaned.length;
    const healthyRows = totalClean - flaggedCount;
    const healthScore = totalClean > 0 ? Math.round((healthyRows / totalClean) * 100) : 100;

    state.cleanedRows = cleaned;
    state.activeFilter = "ALL";
    state.audit = {
      mode: useCustom ? "Custom" : "Automatic",
      totalRaw: rawRecords.length,
      totalClean,
      dupesRemoved,
      emptyDropped,
      fixedCount,
      flaggedCount,
      cleanOnlyCount: Math.max(0, totalClean - fixedCount - flaggedCount),
      categorizedCount,
      healthScore,
      categoryCounts,
    };

    renderDashboard();
    updateStepper(3);
    els.resultsDashboard.hidden = false;
    els.resultsDashboard.scrollIntoView({ behavior: "smooth", block: "start" });
    showToast(`Cleaned (${state.audit.mode} mode) — ${totalClean} records ready`);
  }

  function toTitleCase(str) {
    return str
      .toLowerCase()
      .split(" ")
      .map((w) => (w ? w[0].toUpperCase() + w.slice(1) : ""))
      .join(" ");
  }

  function renderDashboard() {
    const a = state.audit;
    els.kpiTotal.textContent = String(a.totalClean);
    els.kpiFilesSub.textContent = `from ${state.files.length} file${state.files.length === 1 ? "" : "s"}`;
    els.kpiDupes.textContent = String(a.dupesRemoved);
    els.kpiCategorized.textContent = String(a.categorizedCount);
    els.kpiCatSub.textContent = `${Object.keys(a.categoryCounts).length} categories (${a.mode})`;
    els.kpiHealth.textContent = `${a.healthScore}%`;
    els.kpiIssuesSub.innerHTML = `${a.flaggedCount} flagged &bull; ${a.fixedCount} fixed`;

    renderFilterPills();
    renderCharts();
    renderDataTable();
  }

  function renderFilterPills() {
    const cats = Object.entries(state.audit.categoryCounts);
    const pills = [
      `<button type="button" class="filter-pill ${state.activeFilter === "ALL" ? "active" : ""}" data-cat-filter="ALL">All (${state.audit.totalClean})</button>`,
      ...cats.map(
        ([cat, count]) =>
          `<button type="button" class="filter-pill ${state.activeFilter === cat ? "active" : ""}" data-cat-filter="${escapeHtml(cat)}">${escapeHtml(cat)} (${count})</button>`
      ),
    ];
    els.categoryFilterPills.innerHTML = pills.join("");

    els.categoryFilterPills.querySelectorAll("[data-cat-filter]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.activeFilter = btn.getAttribute("data-cat-filter");
        renderFilterPills();
        renderDataTable();
      });
    });
  }

  function renderCharts() {
    if (!window.Chart || !state.audit) return;
    const isDark = document.documentElement.getAttribute("data-theme") === "dark";
    const textColor = isDark ? "#d6c3ca" : "#573d46";
    const gridColor = isDark ? "rgba(244, 63, 94, 0.12)" : "rgba(225, 29, 72, 0.1)";

    const catEntries = Object.entries(state.audit.categoryCounts);
    const palette = ["#f43f5e", "#f59e0b", "#3b82f6", "#10b981", "#8b5cf6", "#fb7185", "#94a3b8"];

    if (state.charts.category) state.charts.category.destroy();
    state.charts.category = new window.Chart($("categoryChart"), {
      type: "doughnut",
      data: {
        labels: catEntries.map(([k]) => k),
        datasets: [
          {
            data: catEntries.map(([, v]) => v),
            backgroundColor: catEntries.map((_, i) => palette[i % palette.length]),
            borderWidth: 0,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: {
            position: "right",
            labels: { color: textColor, boxWidth: 12, font: { size: 12 } },
          },
        },
      },
    });

    if (state.charts.quality) state.charts.quality.destroy();
    state.charts.quality = new window.Chart($("qualityChart"), {
      type: "bar",
      data: {
        labels: ["Clean", "Auto-Fixed", "Needs Review", "Dupes Removed"],
        datasets: [
          {
            label: "Records",
            data: [
              state.audit.cleanOnlyCount,
              state.audit.fixedCount,
              state.audit.flaggedCount,
              state.audit.dupesRemoved,
            ],
            backgroundColor: ["#10b981", "#f43f5e", "#f59e0b", "#64748b"],
            borderRadius: 7,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: { legend: { display: false } },
        scales: {
          x: { ticks: { color: textColor }, grid: { display: false } },
          y: { beginAtZero: true, ticks: { color: textColor, precision: 0 }, grid: { color: gridColor } },
        },
      },
    });
  }

  function renderDataTable() {
    const visibleCols = ["Category", "Status", ...state.allColumns.slice(0, 6), "Source_File"];

    els.tableHead.innerHTML =
      "<tr>" + visibleCols.map((c) => `<th>${escapeHtml(c.replace(/_/g, " "))}</th>`).join("") + "</tr>";

    const filtered = state.cleanedRows.filter((row) => {
      if (state.activeFilter !== "ALL" && row.Category !== state.activeFilter) return false;
      if (!state.searchQuery) return true;
      return visibleCols.some((c) => String(row[c] ?? "").toLowerCase().includes(state.searchQuery));
    });

    const maxPreview = 100;
    const slice = filtered.slice(0, maxPreview);

    els.tableBody.innerHTML = slice
      .map((row) => {
        const tds = visibleCols.map((col) => {
          if (col === "Category") {
            return `<td><span class="tag tag-${row._catColor}">${escapeHtml(row.Category)}</span></td>`;
          }
          if (col === "Status") {
            const color =
              row.Status === "Needs Review" ? "crimson" : row.Status === "Fixed" ? "amber" : "emerald";
            const titleAttr = row._issues ? ` title="${escapeHtml(row._issues)}"` : "";
            return `<td><span class="tag tag-${color}"${titleAttr}>${escapeHtml(row.Status)}${row._issues ? " (" + escapeHtml(row._issues) + ")" : ""}</span></td>`;
          }
          const val = row[col] ?? "";
          return `<td title="${escapeHtml(String(val))}">${escapeHtml(String(val))}</td>`;
        });
        return `<tr>${tds.join("")}</tr>`;
      })
      .join("");

    els.tableFooterNote.textContent =
      filtered.length > maxPreview
        ? `Showing first ${maxPreview} of ${filtered.length} matching records. Export CSV or Excel to download all rows.`
        : `Showing ${filtered.length} of ${state.cleanedRows.length} cleaned records.`;
  }

  function getExportableRows() {
    return state.cleanedRows.map((row) => {
      const out = { Category: row.Category, Status: row.Status, Notes_Flag: row._issues || "" };
      state.allColumns.forEach((col) => {
        out[col] = row[col] ?? "";
      });
      out.Source_File = row.Source_File;
      return out;
    });
  }

  function exportCleanCsv() {
    if (!state.cleanedRows.length) return;
    const csv = window.Papa.unparse(getExportableRows());
    downloadBlob(new Blob([csv], { type: "text/csv;charset=utf-8;" }), "datasort-cleaned.csv");
    showToast("Downloaded datasort-cleaned.csv");
  }

  function exportCleanXlsx() {
    if (!state.cleanedRows.length) return;
    const ws = window.XLSX.utils.json_to_sheet(getExportableRows());
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Cleaned Data");
    window.XLSX.writeFile(wb, "datasort-cleaned.xlsx");
    showToast("Downloaded datasort-cleaned.xlsx");
  }

  async function copySummaryReport() {
    if (!state.audit) return;
    const a = state.audit;
    const catLines = Object.entries(a.categoryCounts)
      .map(([cat, count]) => `- ${cat}: ${count}`)
      .join("\n");

    const report = [
      `DataSort Summary Report (${a.mode} Mode)`,
      `------------------------------------`,
      `Files Processed: ${state.files.length}`,
      `Clean Records: ${a.totalClean} (from ${a.totalRaw} raw)`,
      `Duplicates Removed: ${a.dupesRemoved}`,
      `Formatting Fixed: ${a.fixedCount}`,
      `Flagged for Review: ${a.flaggedCount}`,
      `Data Health: ${a.healthScore}%`,
      ``,
      `Categories:`,
      catLines,
    ].join("\n");

    try {
      await navigator.clipboard.writeText(report);
      showToast("Summary copied to clipboard");
    } catch {
      showToast("Could not copy to clipboard");
    }
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  // ---------- Sample Files (Demo Mode) ----------
  function loadSampleFiles() {
    resetWorkspace(true);

    const sampleRows = [
      { Name: "  maria santos ", Email: "MARIA@ACMECORP.COM", Type: "Founder & CEO", Amount: "5500", Notes: "Urgent: requested onboarding call this week", _sourceFile: "Q4_Contacts.csv" },
      { Name: "john   reyes", Email: "john.reyes@gmail.com", Type: "Marketing Manager", Amount: "1200", Notes: "Interested in weekly data reports", _sourceFile: "Q4_Contacts.csv" },
      { Name: "Maria Santos", Email: "maria@acmecorp.com", Type: "Founder & CEO", Amount: "5500", Notes: "Duplicate form submission", _sourceFile: "Q4_Contacts.csv" },
      { Name: "elena cruz", Email: "elena.cruz@invalid-email", Type: "Operations Director", Amount: "4200", Notes: "Requested CRM audit and cleanup", _sourceFile: "Q4_Contacts.csv" },
      { Name: "david tan", Email: "david@northstar.io", Type: "VP of Sales", Amount: "6800", Notes: "Priority follow-up ASAP", _sourceFile: "Q4_Contacts.csv" },
      { Name: "  sarah lim", Email: "sarahlim@yahoo.com", Type: "Store Owner", Amount: "2400", Notes: "Needs order sheet cleanup", _sourceFile: "Q4_Contacts.csv" },
      { Name: "", Email: "", Type: "", Amount: "", Notes: "", _sourceFile: "Q4_Contacts.csv" },
    ];

    const samplePdfDoc = {
      Name: "Invoice CloudTools Nov 2026",
      Email: "billing@cloudtools.io",
      Type: "Finance / Invoice",
      Amount: "480",
      Notes: "Invoice #CT-8841 — CloudTools Subscription renewal. Total Due: $480.00.",
      _fullText: "Invoice #CT-8841 CloudTools Software Subscription renewal Total Due $480.00 billing@cloudtools.io",
      _sourceFile: "Invoice_CloudTools_Nov.pdf",
    };

    const sampleWordDoc = {
      Name: "Weekly Team Sync Notes",
      Email: "alex@brightops.co",
      Type: "Notes / Docs",
      Amount: "",
      Notes: "Agenda & Action Items: 1) Clean Q4 contacts, 2) Sort vendor invoices, 3) Share updated spreadsheet.",
      _fullText: "Weekly Team Sync Meeting Notes Agenda Action Items follow-up alex@brightops.co",
      _sourceFile: "Weekly_Team_Sync.docx",
    };

    state.files = [
      {
        id: "demo_csv",
        name: "Q4_Contacts.csv",
        ext: "CSV",
        size: "2.4 KB",
        kind: "spreadsheet",
        autoCategory: "Contacts",
        autoColor: "crimson",
        recordCount: sampleRows.length,
        records: sampleRows,
      },
      {
        id: "demo_pdf",
        name: "Invoice_CloudTools_Nov.pdf",
        ext: "PDF",
        size: "148 KB",
        kind: "document",
        autoCategory: "Finance / Invoice",
        autoColor: "amber",
        recordCount: 1,
        wordCount: 42,
        records: [samplePdfDoc],
      },
      {
        id: "demo_docx",
        name: "Weekly_Team_Sync.docx",
        ext: "DOCX",
        size: "36 KB",
        kind: "document",
        autoCategory: "Notes / Docs",
        autoColor: "blue",
        recordCount: 1,
        wordCount: 58,
        records: [sampleWordDoc],
      },
    ];

    state.customRules = [
      { id: "demo_r1", category: "Key Contact", field: "__ALL__", operator: "contains", value: "CEO, Founder, Director, VP", color: "crimson" },
      { id: "demo_r2", category: "Finance / Billing", field: "__ALL__", operator: "contains", value: "invoice, subscription, billing, due", color: "amber" },
    ];

    rebuildColumnDropdown();
    renderUploadedFiles();
    renderRulesList();
    syncCleanButtons();
    updateStepper(2);
    showToast("Sample files loaded (CSV + PDF + DOCX)");
  }

  function resetWorkspace(silent = false) {
    state.files = [];
    state.customRules = [];
    state.cleanedRows = [];
    state.allColumns = [];
    state.audit = null;
    state.activeFilter = "ALL";
    state.searchQuery = "";
    if (els.tableSearch) els.tableSearch.value = "";
    rebuildColumnDropdown();
    renderUploadedFiles();
    renderRulesList();
    syncCleanButtons();
    els.resultsDashboard.hidden = true;
    updateStepper(1);
    if (!silent) showToast("Workspace reset");
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }
})();
