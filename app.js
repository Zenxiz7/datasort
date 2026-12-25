/* =========================================================
   DataSort VA — Smart Document & Data Organizer + Portfolio
   100% Client-Side (CSV, XLSX, PDF, DOCX, TXT, JSON)
   ========================================================= */

(() => {
  "use strict";

  // Configure PDF.js worker if available
  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      "https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js";
  }

  // ---------- Application State ----------
  const state = {
    files: [],          // { id, name, ext, size, autoCategory, autoColor, kind, recordCount, records }
    customRules: [],    // { id, category, field, operator, value, color }
    cleanedRows: [],    // array of processed row objects
    allColumns: [],     // detected data columns across uploaded files
    audit: null,        // { totalRaw, totalClean, dupesRemoved, fixedCount, flaggedCount, categorizedCount, healthScore, categoryCounts }
    activeFilter: "ALL",
    searchQuery: "",
    charts: { category: null, quality: null },
  };

  // ---------- DOM Helpers ----------
  const $ = (id) => document.getElementById(id);

  const els = {
    themeToggle: $("themeToggle"),
    mobileMenuBtn: $("mobileMenuBtn"),
    mobileMenu: $("mobileMenu"),
    dropZone: $("dropZone"),
    fileInput: $("fileInput"),
    loadSampleBtn: $("loadSampleBtn"),
    resetAllBtn: $("resetAllBtn"),
    fileCountSummary: $("fileCountSummary"),
    uploadedFilesWrap: $("uploadedFilesWrap"),
    uploadedFilesGrid: $("uploadedFilesGrid"),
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
    contactForm: $("contactForm"),
    copyEmailBtn: $("copyEmailBtn"),
    yearSpan: $("yearSpan"),
    toast: $("toast"),
  };

  // ---------- Init ----------
  document.addEventListener("DOMContentLoaded", () => {
    if (els.yearSpan) els.yearSpan.textContent = new Date().getFullYear();
    initTheme();
    initNavigation();
    initDropZone();
    initRuleBuilder();
    initCleaningAndExport();
    initContact();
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
    }, 3200);
  }

  // ---------- Theme Toggle (Light Default + Dark Toggle) ----------
  function initTheme() {
    const saved = localStorage.getItem("ross_va_theme");
    const theme = saved === "dark" ? "dark" : "light";
    document.documentElement.setAttribute("data-theme", theme);

    els.themeToggle?.addEventListener("click", () => {
      const current = document.documentElement.getAttribute("data-theme");
      const next = current === "dark" ? "light" : "dark";
      document.documentElement.setAttribute("data-theme", next);
      localStorage.setItem("ross_va_theme", next);
      if (state.audit) renderCharts();
    });
  }

  function initNavigation() {
    els.mobileMenuBtn?.addEventListener("click", () => {
      els.mobileMenu.hidden = !els.mobileMenu.hidden;
    });
    els.mobileMenu?.querySelectorAll("a").forEach((a) => {
      a.addEventListener("click", () => {
        els.mobileMenu.hidden = true;
      });
    });
  }

  // ---------- Stepper UI ----------
  function updateStepper(activeStep) {
    document.querySelectorAll("[data-step-indicator]").forEach((el) => {
      const stepNum = Number(el.getAttribute("data-step-indicator"));
      el.classList.remove("active", "completed");
      if (stepNum < activeStep) el.classList.add("completed");
      if (stepNum === activeStep) el.classList.add("active");
    });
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

    els.loadSampleBtn?.addEventListener("click", loadSampleMessyPack);
    els.resetAllBtn?.addEventListener("click", resetWorkspace);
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
        showToast(`Could not parse ${file.name}: ${err.message || "Unsupported content"}`);
      }
    }

    if (added > 0) {
      rebuildColumnDropdown();
      renderUploadedFiles();
      renderRulesList();
      els.runCleanBtn.disabled = false;
      updateStepper(2);
      showToast(`Loaded & auto-categorized ${added} file${added > 1 ? "s" : ""}!`);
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

    // Document formats: PDF, DOCX, TXT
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
      Role_or_Type: auto.label,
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
      throw new Error("PDF.js library did not load.");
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
      return { label: "Invoice / Finance", color: "amber" };
    }
    if (/(lead|prospect|ceo|founder|linkedin|email|phone|company|crm|contact)/.test(hay)) {
      return { label: "Lead / Contact List", color: "teal" };
    }
    if (/(meeting|minutes|agenda|action items|sop|checklist|standup|sync|onboarding)/.test(hay)) {
      return { label: "Meeting Notes / SOP", color: "blue" };
    }
    if (/(contract|agreement|nda|confidential|policy|terms|signature)/.test(hay)) {
      return { label: "Contract / Legal", color: "violet" };
    }
    if (/(inventory|sku|product|stock|price|order|shipping)/.test(hay)) {
      return { label: "Orders / Inventory", color: "emerald" };
    }
    return kind === "spreadsheet"
      ? { label: "General Dataset", color: "slate" }
      : { label: "General Document", color: "slate" };
  }

  function formatBytes(bytes) {
    if (!bytes && bytes !== 0) return "Demo";
    if (bytes < 1024) return bytes + " B";
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
    return (bytes / (1024 * 1024)).toFixed(1) + " MB";
  }

  function renderUploadedFiles() {
    const totalRecords = getAllRawRecords().length;
    if (!state.files.length) {
      els.uploadedFilesWrap.hidden = true;
      els.fileCountSummary.textContent = "No files loaded yet";
      els.runCleanBtn.disabled = true;
      return;
    }

    els.uploadedFilesWrap.hidden = false;
    els.fileCountSummary.textContent = `${state.files.length} file${state.files.length > 1 ? "s" : ""} loaded (${totalRecords} total records)`;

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
          <span>${f.kind === "spreadsheet" ? `${f.recordCount} rows` : `${f.wordCount || 0} words extracted`}</span>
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

  // ---------- Step 2: Pre-Clean Custom Categorizer ----------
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

    // Quick Presets
    document.querySelectorAll("[data-preset]").forEach((btn) => {
      btn.addEventListener("click", () => applyPreset(btn.getAttribute("data-preset")));
    });
  }

  function applyPreset(presetKey) {
    const presets = {
      leads: [
        { category: "Hot Decision Maker", field: "__ALL__", operator: "contains", value: "CEO, Founder, Director, VP, Owner", color: "emerald" },
        { category: "Urgent Follow-Up", field: "__ALL__", operator: "contains", value: "urgent, asap, ready, demo, call", color: "rose" },
        { category: "High Budget", field: "Budget", operator: "gt", value: "3000", color: "teal" },
      ],
      expenses: [
        { category: "SaaS / Software", field: "__ALL__", operator: "contains", value: "cloud, software, subscription, notion, slack, zoom", color: "blue" },
        { category: "Urgent Invoice", field: "__ALL__", operator: "contains", value: "invoice, due, billing, overdue, payment", color: "amber" },
      ],
      docs: [
        { category: "Finance & Billing", field: "__ALL__", operator: "contains", value: "invoice, receipt, billing, total due, usd, php", color: "amber" },
        { category: "Action / Meeting", field: "__ALL__", operator: "contains", value: "meeting, action items, agenda, follow-up, sync", color: "blue" },
        { category: "Client Contacts", field: "__ALL__", operator: "contains", value: "lead, founder, manager, prospect", color: "teal" },
      ],
      emailType: [
        { category: "Personal Email", field: "Email", operator: "contains", value: "gmail.com, yahoo.com, hotmail.com", color: "amber" },
        { category: "Work Domain", field: "Email", operator: "not_contains", value: "gmail.com, yahoo.com, hotmail.com", color: "teal" },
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
    showToast(`Applied "${presetKey}" category preset!`);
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
        `<div class="empty-inline">No custom category rules yet. Type a category name &amp; keywords above, or click a Quick Preset!</div>`;
      els.liveMatchPreview.textContent = rawRecords.length
        ? `${rawRecords.length} records ready — add custom rules above or run clean with auto-categories`
        : "Add rules above or pick a preset to auto-tag your data before cleaning";
      return;
    }

    let matchedSet = new Set();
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
      ? `Live pre-clean preview: ${matchedSet.size} of ${rawRecords.length} records match your custom categories`
      : `${state.customRules.length} custom rule${state.customRules.length > 1 ? "s" : ""} ready — drop files in Step 1 to see live matches`;

    els.rulesList.querySelectorAll("[data-del-rule]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.getAttribute("data-del-rule");
        state.customRules = state.customRules.filter((r) => r.id !== id);
        renderRulesList();
      });
    });
  }

  // ---------- Step 3: Cleaning, Auditing & Export ----------
  function initCleaningAndExport() {
    els.runCleanBtn?.addEventListener("click", runCleanAndAudit);
    els.tableSearch?.addEventListener("input", (e) => {
      state.searchQuery = e.target.value.toLowerCase();
      renderDataTable();
    });
    els.exportCsvBtn?.addEventListener("click", exportCleanCsv);
    els.exportXlsxBtn?.addEventListener("click", exportCleanXlsx);
    els.copySummaryBtn?.addEventListener("click", copyClientReport);
  }

  function runCleanAndAudit() {
    const rawRecords = getAllRawRecords();
    if (!rawRecords.length) {
      showToast("Drop at least one file (or load the sample pack) first.");
      return;
    }

    const doDedupe = els.optDedupe.checked;
    const doTrim = els.optTrim.checked;
    const doCase = els.optCase.checked;
    const doValidate = els.optValidateEmail.checked;
    const doDropEmpty = els.optDropEmpty.checked;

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

      // Normalize visible columns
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

      // Apply Pre-Clean Custom Categories first; fallback to Auto File Category
      const matchedRule = state.customRules.find((rule) =>
        evaluateRuleOnRecord(rule, { ...row, _fullText: raw._fullText || "", _sourceFile: raw._sourceFile })
      );

      const finalCategory = matchedRule ? matchedRule.category : raw._autoFileCategory || "Uncategorized";
      const finalColor = matchedRule ? matchedRule.color : raw._autoFileColor || "slate";
      if (matchedRule || raw._autoFileCategory) categorizedCount++;

      // Deduplicate by email (if present) or full content fingerprint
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

      // Validate emails & missing key fields
      if (doValidate) {
        const emailCol = state.allColumns.find((c) => c.toLowerCase().includes("email"));
        if (emailCol) {
          const em = row[emailCol];
          if (em && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(em)) {
            issues.push("Invalid email");
          } else if (!em && raw._autoFileCategory === "Lead / Contact List") {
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
    showToast(`Audit complete! ${totalClean} records organized (${healthScore}% health score).`);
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
    els.kpiCatSub.textContent = `${Object.keys(a.categoryCounts).length} distinct categories`;
    els.kpiHealth.textContent = `${a.healthScore}%`;
    els.kpiIssuesSub.textContent = `${a.flaggedCount} flagged &bull; ${a.fixedCount} auto-fixed`;
    els.kpiIssuesSub.innerHTML = `${a.flaggedCount} flagged &bull; ${a.fixedCount} auto-fixed`;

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
    const textColor = isDark ? "#cbd5e1" : "#334155";
    const gridColor = isDark ? "rgba(148,163,184,0.14)" : "rgba(15,23,42,0.08)";

    const catEntries = Object.entries(state.audit.categoryCounts);
    const palette = ["#0d9488", "#2563eb", "#f59e0b", "#10b981", "#e11d48", "#7c3aed", "#64748b"];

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
            backgroundColor: ["#10b981", "#0d9488", "#f59e0b", "#64748b"],
            borderRadius: 6,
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
              row.Status === "Needs Review" ? "rose" : row.Status === "Fixed" ? "teal" : "emerald";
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
      const out = { Category: row.Category, Audit_Status: row.Status, Audit_Notes: row._issues || "" };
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
    downloadBlob(new Blob([csv], { type: "text/csv;charset=utf-8;" }), "datasort-va-cleaned.csv");
    showToast("Downloaded cleaned CSV!");
  }

  function exportCleanXlsx() {
    if (!state.cleanedRows.length) return;
    const ws = window.XLSX.utils.json_to_sheet(getExportableRows());
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Cleaned Data");
    window.XLSX.writeFile(wb, "datasort-va-cleaned.xlsx");
    showToast("Downloaded cleaned Excel (.xlsx)!");
  }

  async function copyClientReport() {
    if (!state.audit) return;
    const a = state.audit;
    const catLines = Object.entries(a.categoryCounts)
      .map(([cat, count]) => `• ${cat}: ${count}`)
      .join("\n");

    const report = [
      `DataSort VA — Client Data & Document Audit Report`,
      `Prepared by: Ross Mathew Philip C. Gequilapo (Tech & Ops VA)`,
      `--------------------------------------------------`,
      `Files Processed: ${state.files.length}`,
      `Clean Records Ready: ${a.totalClean} (from ${a.totalRaw} raw records)`,
      `Duplicates Removed: ${a.dupesRemoved}`,
      `Auto-Fixed Formatting: ${a.fixedCount}`,
      `Flagged for Review: ${a.flaggedCount}`,
      `Data Health Score: ${a.healthScore}%`,
      ``,
      `Category Breakdown:`,
      catLines,
    ].join("\n");

    try {
      await navigator.clipboard.writeText(report);
      showToast("Client audit report copied to clipboard!");
    } catch {
      showToast("Could not access clipboard in this browser.");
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

  // ---------- 1-Click Sample Messy Pack (Demo Mode) ----------
  function loadSampleMessyPack() {
    resetWorkspace(true);

    const sampleLeadRows = [
      { Name: "  maria santos ", Email: "MARIA@ACMECORP.COM", Role_or_Type: "Founder & CEO", Budget: "5500", Notes: "Urgent: wants VA ops support this week", _sourceFile: "Q4_Client_Leads.csv" },
      { Name: "john   reyes", Email: "john.reyes@gmail.com", Role_or_Type: "Marketing Manager", Budget: "1200", Notes: "Needs weekly lead list cleanup", _sourceFile: "Q4_Client_Leads.csv" },
      { Name: "Maria Santos", Email: "maria@acmecorp.com", Role_or_Type: "Founder & CEO", Budget: "5500", Notes: "Duplicate entry from web form", _sourceFile: "Q4_Client_Leads.csv" },
      { Name: "elena cruz", Email: "elena.cruz@invalid-email", Role_or_Type: "Operations Director", Budget: "4200", Notes: "Asked for CRM audit & SOPs", _sourceFile: "Q4_Client_Leads.csv" },
      { Name: "david tan", Email: "david@northstar.io", Role_or_Type: "VP of Sales", Budget: "6800", Notes: "Ready for discovery call ASAP", _sourceFile: "Q4_Client_Leads.csv" },
      { Name: "  sarah lim", Email: "sarahlim@yahoo.com", Role_or_Type: "E-commerce Owner", Budget: "2400", Notes: "Needs inbox & order tracking help", _sourceFile: "Q4_Client_Leads.csv" },
      { Name: "", Email: "", Role_or_Type: "", Budget: "", Notes: "", _sourceFile: "Q4_Client_Leads.csv" },
    ];

    const samplePdfDoc = {
      Name: "Invoice CloudTools Nov 2026",
      Email: "billing@cloudtools.io",
      Role_or_Type: "Invoice / Finance",
      Budget: "480",
      Notes: "Invoice #CT-8841 — CloudTools SaaS Subscription renewal. Total Due: $480.00. Payment due in 7 days.",
      _fullText: "Invoice #CT-8841 CloudTools SaaS Software Subscription renewal Total Due $480.00 billing@cloudtools.io",
      _sourceFile: "Invoice_CloudTools_Nov.pdf",
    };

    const sampleWordDoc = {
      Name: "Weekly Founder Sync Notes",
      Email: "alex@brightops.co",
      Role_or_Type: "Meeting Notes / SOP",
      Budget: "",
      Notes: "Agenda & Action Items: 1) Clean Q4 CRM leads, 2) Organize vendor invoices, 3) Draft inbox zero SOP.",
      _fullText: "Weekly Founder Sync Meeting Notes Agenda Action Items SOP follow-up alex@brightops.co",
      _sourceFile: "Weekly_Founder_Sync.docx",
    };

    state.files = [
      {
        id: "demo_csv",
        name: "Q4_Client_Leads.csv",
        ext: "CSV",
        size: "2.4 KB",
        kind: "spreadsheet",
        autoCategory: "Lead / Contact List",
        autoColor: "teal",
        recordCount: sampleLeadRows.length,
        records: sampleLeadRows,
      },
      {
        id: "demo_pdf",
        name: "Invoice_CloudTools_Nov.pdf",
        ext: "PDF",
        size: "148 KB",
        kind: "document",
        autoCategory: "Invoice / Finance",
        autoColor: "amber",
        recordCount: 1,
        wordCount: 42,
        records: [samplePdfDoc],
      },
      {
        id: "demo_docx",
        name: "Weekly_Founder_Sync.docx",
        ext: "DOCX",
        size: "36 KB",
        kind: "document",
        autoCategory: "Meeting Notes / SOP",
        autoColor: "blue",
        recordCount: 1,
        wordCount: 58,
        records: [sampleWordDoc],
      },
    ];

    // Pre-populate 2 helpful custom rules so the user immediately sees pre-clean categorization
    state.customRules = [
      { id: "demo_r1", category: "Hot Decision Maker", field: "__ALL__", operator: "contains", value: "CEO, Founder, Director, VP", color: "emerald" },
      { id: "demo_r2", category: "Finance / SaaS Bill", field: "__ALL__", operator: "contains", value: "invoice, subscription, billing, due", color: "amber" },
    ];

    rebuildColumnDropdown();
    renderUploadedFiles();
    renderRulesList();
    els.runCleanBtn.disabled = false;
    updateStepper(2);
    showToast("Sample messy pack (CSV + PDF + DOCX) loaded! Tweak rules or click Run Clean.");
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
    els.resultsDashboard.hidden = true;
    updateStepper(1);
    if (!silent) showToast("Workspace reset.");
  }

  // ---------- Contact Form ----------
  function initContact() {
    els.contactForm?.addEventListener("submit", (e) => {
      e.preventDefault();
      const name = $("clientName").value.trim();
      const email = $("clientEmail").value.trim();
      const need = $("clientNeed").value;
      const msg = $("clientMsg").value.trim();

      const subject = encodeURIComponent(`VA Inquiry: ${need} — from ${name}`);
      const body = encodeURIComponent(
        `Hi Ross,\n\nMy name is ${name} (${email}).\nI'm looking for help with: ${need}.\n\nDetails:\n${msg}\n\nBest,\n${name}`
      );
      window.location.href = `mailto:rossmathewphilipgequilapo@gmail.com?subject=${subject}&body=${body}`;
      showToast("Opening your email client with a drafted message!");
    });

    els.copyEmailBtn?.addEventListener("click", async () => {
      try {
        await navigator.clipboard.writeText("rossmathewphilipgequilapo@gmail.com");
        showToast("Copied rossmathewphilipgequilapo@gmail.com!");
      } catch {
        showToast("Email: rossmathewphilipgequilapo@gmail.com");
      }
    });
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
