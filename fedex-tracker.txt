(function (global) {
  "use strict";

  // Vendored local pdf.js worker (no CDN dependency).
  if (global.pdfjsLib && global.pdfjsLib.GlobalWorkerOptions) {
    global.pdfjsLib.GlobalWorkerOptions.workerSrc = "vendor/pdf.worker.min.js";
  }

  // Power Automate flow endpoints for the Shipments table in the shared
  // Hardware Tracker workbook. Credentials and Projects are reused from
  // Hardware Management's main EXCEL_LOAD_URL via syncLookups().
  const FEDEX_WRITE_URL =
    "https://default9b415834803a4da0afdcfe6b1d52d6.49.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/09/workflows/0c11aa6f378d43329be14b5836aee79a/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=l566c9iR8sVBEwGVbdWO1erfuf0U0uEeWabXfm6pjzw";

  const FEDEX_READ_URL =
    "https://default9b415834803a4da0afdcfe6b1d52d6.49.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/10/workflows/a8681121066d4f16a53f81e25814a494/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=hvEQwuxmJXIsUIxOyAUlrnZKScGDwRR4baOGEX0eZGA";

  const FEDEX_DELETE_URL =
    "https://default9b415834803a4da0afdcfe6b1d52d6.49.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/14/workflows/ed7dcdb7f78a4ce2be55dd9624698b5c/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=R_ub5Kxx8OGXEvI_eKMNsq4Ntub1iIV6fTv9M9keDpk";

  // All three flows go through the app's access-key helper (window.hwFlowFetch,
  // defined in index.html). They're registered in its keyed-URL list here, so
  // each URL lives in one place only. hwFlowFetch adds ?hwkey=<key> to the GET
  // (read) and "accessKey" to the JSON body of the POSTs (write, delete),
  // throws an error with .unauthorized = true on HTTP 401/403, and raises the
  // "Access key missing or wrong" prompt. A flow that doesn't check the key yet
  // simply ignores the extra field/parameter. Without index.html's helper (this
  // file used on its own) it falls back to a plain fetch with the same request.
  (function registerKeyedFlows() {
    const ak = global.HWAccessKey;
    if (!ak || !Array.isArray(ak.keyedUrls)) return;
    [FEDEX_WRITE_URL, FEDEX_READ_URL, FEDEX_DELETE_URL].forEach((u) => {
      if (u && ak.keyedUrls.indexOf(u) < 0) ak.keyedUrls.push(u);
    });
  })();
  function flowFetch(url, opts) {
    if (typeof global.hwFlowFetch === "function") return global.hwFlowFetch(url, opts);
    const o = opts || {};
    const method = String(o.method || "GET").toUpperCase();
    return method === "GET"
      ? fetch(url)
      : fetch(url, { method, headers: { "Content-Type": "application/json" }, body: JSON.stringify(o.json || {}) });
  }
  // A key check that answered 200 with {"error":"unauthorized"} is a rejection too.
  function bodyRejected(data) {
    const ak = global.HWAccessKey;
    if (ak && typeof ak.bodyIsUnauthorized === "function" && ak.bodyIsUnauthorized(data)) {
      if (typeof ak.noteRejected === "function") ak.noteRejected();
      const e = new Error("Access key missing or wrong");
      e.unauthorized = true;
      return e;
    }
    return null;
  }
  const KEY_TOAST = "Access key missing or wrong — enter it with 🔑 Access key under the header. Nothing was changed.";
  let historyUnauthorized = false;

  const HW_MASTER_PROJECT = "Master Inventory";
  const LOG_PAGE_SIZE = 10;

  let credentials = [];
  let projects = [];
  let getCurrentUser = () => null;
  let getLookups = null;
  let initialized = false;
  let historyLoadedOnce = false;
  let historyInitialFetchStarted = false;

  const rowRecords = new WeakMap();
  let logPage = 0;
  let currentParsed = null;
  const shipmentHistory = [];
  let parseQueue = [];
  let queueIndex = 0;

  const largePreviewCache = new WeakMap();
  let lightboxReturnFocus = null;
  let overviewReturnFocus = null;

  const $ = (id) => document.getElementById(id);

  // Read an Excel column strictly by header name (never by position),
  // tolerating incidental casing or surrounding whitespace in headers.
  function colVal(row, headerName) {
    if (!row || typeof row !== "object") return undefined;
    if (Object.prototype.hasOwnProperty.call(row, headerName)) return row[headerName];
    const target = headerName.toLowerCase();
    for (const k of Object.keys(row)) {
      if (k.trim().toLowerCase() === target) return row[k];
    }
    return undefined;
  }

  function toBool(v) {
    if (v === true || v === 1) return true;
    if (typeof v === "string") return v.trim().toLowerCase() === "true" || v.trim() === "1";
    return false;
  }

  function toNumOrNull(v) {
    if (v === "" || v === undefined || v === null) return null;
    const n = Number(v);
    return isNaN(n) ? null : n;
  }

  function toStr(v) {
    return v === null || v === undefined ? "" : String(v);
  }

  function toStrOrNull(v) {
    return v === null || v === undefined || v === "" ? null : String(v);
  }

  function excelSerialToISODate(serial) {
    const ms = Date.UTC(1899, 11, 30) + Number(serial) * 86400000;
    return new Date(ms).toISOString().slice(0, 10);
  }

  function normalizeShipDate(v) {
    const s = toStr(v);
    if (!s) return "";
    if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
    if (/^\d+(\.\d+)?$/.test(s)) return excelSerialToISODate(s);
    return s;
  }

  function escapeAttr(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/"/g, "&quot;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/\n/g, "&#10;");
  }

  function escapeHtml(str) {
    const div = document.createElement("div");
    div.textContent = str == null ? "" : String(str);
    return div.innerHTML;
  }

  // ---------- Toasts & Confirm Modal ----------
  function showToast(message, { type = "info", duration = 5000 } = {}) {
    const container = $("fedex-toast-container");
    if (!container) return;
    const toast = document.createElement("div");
    toast.className = `fdx-toast fdx-toast-${type}`;
    toast.textContent = message;
    toast.title = "Click to dismiss";
    toast.addEventListener("click", () => toast.remove());
    container.appendChild(toast);
    if (duration) setTimeout(() => toast.remove(), duration);
  }

  function showConfirm({ title, message, confirmLabel = "Confirm", cancelLabel = "Cancel", danger = false }) {
    return new Promise((resolve) => {
      const backdrop = document.createElement("div");
      backdrop.className = "fdx-modal-backdrop fdx-confirm-modal";
      backdrop.innerHTML = `
        <div class="fdx-modal">
          <h2>${escapeHtml(title)}</h2>
          <p>${escapeHtml(message)}</p>
          <div class="fdx-modal-actions">
            <button class="fdx-btn" data-action="cancel" type="button">${escapeHtml(cancelLabel)}</button>
            <button class="${danger ? "fdx-btn fdx-btn-danger" : "fdx-btn fdx-btn-primary"}" data-action="confirm" type="button">${escapeHtml(confirmLabel)}</button>
          </div>
        </div>
      `;
      function close(result) {
        backdrop.remove();
        document.removeEventListener("keydown", onKeydown);
        resolve(result);
      }
      function onKeydown(e) {
        if (e.key === "Escape") close(false);
      }
      backdrop.addEventListener("click", (e) => {
        if (e.target === backdrop) close(false);
      });
      backdrop.querySelector('[data-action="cancel"]').addEventListener("click", () => close(false));
      backdrop.querySelector('[data-action="confirm"]').addEventListener("click", () => close(true));
      document.addEventListener("keydown", onKeydown);
      document.body.appendChild(backdrop);
    });
  }

  // ---------- Shipment type helpers ----------
  const SCOPE_LABELS = {
    domestic: "Domestic",
    international: "International",
    intlDomestic: "International-domestic",
  };

  function scopeToExcel(code) {
    return SCOPE_LABELS[code] || "";
  }

  function scopeFromExcel(v) {
    const s = toStr(v).trim().toLowerCase().replace(/[\s_]+/g, "-");
    if (!s) return "";
    if (s === "domestic") return "domestic";
    if (s === "international") return "international";
    if (s === "international-domestic" || s === "intl-domestic" || s === "intldomestic") return "intlDomestic";
    return "";
  }

  function scopeFromBool(isInternational) {
    if (isInternational === null || isInternational === undefined) return "";
    return isInternational ? "international" : "domestic";
  }

  function rowScope(r) {
    return r.shipScope || scopeFromBool(r.isInternational) || "domestic";
  }

  function scopePill(r) {
    const scope = rowScope(r);
    if (scope === "intlDomestic") {
      return '<span class="fdx-pill fdx-pill-intldom" title="International-domestic: shipped within another country">Intl-Dom</span>';
    }
    if (scope === "international") return '<span class="fdx-pill fdx-pill-intl">Intl</span>';
    return '<span class="fdx-pill fdx-pill-domestic">US</span>';
  }

  // ---------- Lookups synced from Hardware Management ----------
  function syncLookups(hwCredentials, hwBuckets, hwArchived) {
    credentials = (hwCredentials || [])
      .filter((r) => r && (r.login || r.name))
      .map((r) => ({
        name: toStr(r.name).trim(),
        login: toStr(r.login).trim(),
        role: toStr(r.role).trim(),
      }));

    const seen = new Set();
    const list = [];
    for (const b of hwBuckets || []) {
      const name = toStr(b).trim();
      if (!name || name === HW_MASTER_PROJECT || seen.has(name)) continue;
      seen.add(name);
      list.push({ name, archived: false });
    }
    for (const a of hwArchived || []) {
      const name = toStr(typeof a === "string" ? a : a && a.name).trim();
      if (!name || name === HW_MASTER_PROJECT || seen.has(name)) continue;
      seen.add(name);
      list.push({ name, archived: true });
    }
    projects = list;
    populateProjectDropdowns();
  }

  function populateProjectDropdowns() {
    const sel = $("fedex-f-project");
    if (sel) {
      const keep = sel.value;
      sel.innerHTML = '<option value="" disabled selected>Choose a project…</option>';
      for (const p of projects) {
        const opt = document.createElement("option");
        opt.value = p.name;
        opt.textContent = p.archived ? `${p.name} (archived)` : p.name;
        sel.appendChild(opt);
      }
      if (keep && projects.some((p) => p.name === keep)) sel.value = keep;
    }

    const projectSel = $("fedex-exp-project");
    if (projectSel) {
      const keepExp = projectSel.value;
      projectSel.innerHTML = '<option value="">All projects</option>';
      const projectNames = new Set(projects.map((p) => p.name));
      for (const p of projects) {
        const opt = document.createElement("option");
        opt.value = p.name;
        opt.textContent = p.archived ? `${p.name} (archived)` : p.name;
        projectSel.appendChild(opt);
      }
      for (const r of shipmentHistory) {
        if (r.project && !projectNames.has(r.project)) {
          projectNames.add(r.project);
          const opt = document.createElement("option");
          opt.value = r.project;
          opt.textContent = r.project;
          projectSel.appendChild(opt);
        }
      }
      projectSel.value = projectNames.has(keepExp) ? keepExp : "";
    }

    const bySel = $("fedex-exp-submitted-by");
    if (bySel) {
      const keepBy = bySel.value;
      bySel.innerHTML = '<option value="">Everyone</option>';
      const names = new Set();
      for (const c of credentials) {
        if (!c.name || names.has(c.name)) continue;
        names.add(c.name);
        const opt = document.createElement("option");
        opt.value = c.name;
        opt.textContent = c.name;
        bySel.appendChild(opt);
      }
      for (const r of shipmentHistory) {
        if (r.submittedBy && !names.has(r.submittedBy)) {
          names.add(r.submittedBy);
          const opt = document.createElement("option");
          opt.value = r.submittedBy;
          opt.textContent = r.submittedBy;
          bySel.appendChild(opt);
        }
      }
      bySel.value = names.has(keepBy) ? keepBy : "";
    }
  }

  // ---------- Sub-tabs ----------
  function switchSubTab(name) {
    const onLog = name === "log";
    $("fedex-tab-btn-log").classList.toggle("active", onLog);
    $("fedex-tab-btn-expenses").classList.toggle("active", !onLog);
    $("fedex-tab-log").hidden = !onLog;
    $("fedex-tab-expenses").hidden = onLog;
    if (!onLog) renderExpenses();
  }

  // ---------- Dropzone & PDF parsing ----------
  async function handleFile(file) {
    if (file.type !== "application/pdf" && !file.name.toLowerCase().endsWith(".pdf")) {
      showToast("Please drop a PDF label file.", { type: "error" });
      return;
    }
    const dropzoneIdle = $("fedex-dropzone-idle");
    const dropzoneBusy = $("fedex-dropzone-busy");
    const fileInput = $("fedex-file-input");

    dropzoneIdle.hidden = true;
    dropzoneBusy.hidden = false;
    let records = null;
    try {
      records = await global.FedexParser.parseFedexLabelFile(file);
    } catch (err) {
      console.error(err);
      showToast("Couldn't read that PDF — the file may be corrupted.", { type: "error" });
      return;
    } finally {
      dropzoneIdle.hidden = false;
      dropzoneBusy.hidden = true;
      fileInput.value = "";
    }

    if (records.length) {
      parseQueue = records;
      queueIndex = 0;
      loadQueueItem();
      return;
    }

    const manual = await showConfirm({
      title: "Not a FedEx label",
      message:
        `The app can't read "${file.name}" automatically — it may be from another carrier.\n\n` +
        "Enter the details by hand? The label stays visible next to the form.",
      confirmLabel: "Enter manually",
    });
    if (!manual) return;
    try {
      parseQueue = [await global.FedexParser.buildManualRecord(file)];
      queueIndex = 0;
      loadQueueItem();
    } catch (err) {
      console.error(err);
      showToast("Couldn't open that PDF for manual entry.", { type: "error" });
    }
  }

  function loadQueueItem() {
    closeLabelLightbox();
    currentParsed = parseQueue[queueIndex];
    populateConfirmForm(currentParsed);

    const note = $("fedex-queue-position-note");
    if (parseQueue.length > 1) {
      note.hidden = false;
      note.textContent = `Shipment ${queueIndex + 1} of ${parseQueue.length} found in this PDF — reviewing one at a time.`;
    } else {
      note.hidden = true;
    }
  }

  function advanceQueue() {
    queueIndex++;
    if (queueIndex < parseQueue.length) {
      loadQueueItem();
    } else {
      parseQueue = [];
      queueIndex = 0;
      currentParsed = null;
      $("fedex-confirm-card").hidden = true;
    }
  }

  // ---------- Confirm form ----------
  function populateConfirmForm(parsed) {
    $("fedex-source-file-name").textContent = parsed.sourceFile;
    $("fedex-confirm-sub-intro").textContent = parsed.isManual ? "Manual entry for" : "Auto-parsed from";
    $("fedex-confirm-sub-rest").textContent = parsed.isManual
      ? " — fill in the details from the label, then add the project and price."
      : " — check anything flagged below, then add the project and price.";

    const previewImg = $("fedex-label-preview-img");
    const previewBtn = $("fedex-label-preview-btn");
    if (parsed.previewDataUrl) {
      previewImg.src = parsed.previewDataUrl;
      previewBtn.hidden = false;
    } else {
      previewImg.src = "";
      previewBtn.hidden = true;
    }
    $("fedex-f-tracking-number").value = parsed.trackingNumber || "";
    $("fedex-f-ship-date").value = parsed.shipDate || "";
    $("fedex-f-service").value = parsed.service || "";
    $("fedex-f-dest-country").value = parsed.destCountry || "";
    $("fedex-f-carrier").value = parsed.carrier || "";
    $("fedex-f-ship-scope").value = parsed.isManual ? "" : scopeFromBool(parsed.isInternational);

    const isManual = Boolean(parsed.isManual);
    $("fedex-manual-banner").hidden = !isManual;
    document.querySelectorAll("#fedex-confirm-card .fdx-manual-only").forEach((el) => (el.hidden = !isManual));
    $("fedex-f-dest-country").readOnly = !isManual;
    document.querySelectorAll("#fedex-confirm-card .fdx-field-missing").forEach((el) => el.classList.remove("fdx-field-missing"));

    const multiBanner = $("fedex-multi-piece-banner");
    const pieceRow = $("fedex-piece-tracking-row");
    if (parsed.isMultiPiece) {
      multiBanner.hidden = false;
      multiBanner.textContent = `Multi-piece shipment — ${parsed.pieceCount} boxes bundled under this master tracking number.`;
      pieceRow.hidden = false;
      $("fedex-f-piece-tracking-numbers").value = parsed.pieces
        .map((p) => p.trackingNumber)
        .filter((t) => t && t !== parsed.trackingNumber)
        .join(", ");
      const breakdown = parsed.pieces.map((p) => `${p.weight ?? "?"} ${p.weightUnit ?? ""}`.trim()).join(", ");
      $("fedex-f-weight").value = parsed.totalWeight
        ? `${parsed.totalWeight} ${parsed.totalWeightUnit} total (${parsed.pieceCount} pieces: ${breakdown})`
        : "";
    } else {
      multiBanner.hidden = true;
      pieceRow.hidden = true;
      $("fedex-f-piece-tracking-numbers").value = "";
      $("fedex-f-weight").value = parsed.weight ? `${parsed.weight} ${parsed.weightUnit}` : "";
    }

    $("fedex-f-dimensions").value = parsed.dimensions || "";
    $("fedex-f-reference").value = parsed.reference || "";

    const invPoDeptParts = [];
    if (parsed.invoice) invPoDeptParts.push(`INV ${parsed.invoice}`);
    if (parsed.po) invPoDeptParts.push(`PO ${parsed.po}`);
    if (parsed.dept) invPoDeptParts.push(`DEPT ${parsed.dept}`);
    $("fedex-f-inv-po-dept").value = invPoDeptParts.join(" · ");

    $("fedex-f-sender-name").value = parsed.sender.name || "";
    $("fedex-f-sender-address").value = parsed.sender.address || "";
    $("fedex-f-sender-phone").value = parsed.sender.phone || "";
    $("fedex-f-recipient-name").value = parsed.recipient.name || "";
    $("fedex-f-recipient-address").value = parsed.recipient.address || "";
    $("fedex-f-recipient-phone").value = parsed.recipient.phone || "";

    const confPill = $("fedex-service-confidence-pill");
    if (parsed.isManual || parsed.serviceConfidence === "labeled") {
      confPill.hidden = true;
    } else if (parsed.serviceConfidence) {
      confPill.hidden = false;
      confPill.className = "fdx-pill fdx-pill-review";
      confPill.textContent = "inferred — confirm";
    } else {
      confPill.hidden = false;
      confPill.className = "fdx-pill fdx-pill-review";
      confPill.textContent = "not found — enter manually";
    }

    const banner = $("fedex-warnings-banner");
    const list = $("fedex-warnings-list");
    list.innerHTML = "";
    if (parsed.warnings && parsed.warnings.length) {
      banner.hidden = false;
      for (const w of parsed.warnings) {
        const li = document.createElement("li");
        li.textContent = w;
        list.appendChild(li);
      }
    } else {
      banner.hidden = true;
    }

    $("fedex-f-project").value = "";
    $("fedex-f-price").value = "";
    $("fedex-f-notes").value = "";

    const confirmCard = $("fedex-confirm-card");
    confirmCard.hidden = false;
    confirmCard.scrollIntoView({ behavior: "smooth", block: "start" });
  }

  // ---------- Label preview lightbox ----------
  function setLightboxZoom(zoomed) {
    $("fedex-label-lightbox-stage").classList.toggle("zoomed", zoomed);
    $("fedex-label-lightbox-zoom").textContent = zoomed ? "Fit to window" : "Zoom in";
  }

  async function openLabelLightbox() {
    const parsed = currentParsed;
    if (!parsed || !parsed.previewDataUrl) return;
    const lightbox = $("fedex-label-lightbox");
    const lightboxImg = $("fedex-label-lightbox-img");
    const lightboxLoading = $("fedex-label-lightbox-loading");

    lightboxReturnFocus = document.activeElement;
    $("fedex-label-lightbox-title").textContent =
      parsed.trackingNumber ? `Tracking # ${parsed.trackingNumber}` : parsed.sourceFile || "Label preview";
    setLightboxZoom(false);
    lightboxImg.src = largePreviewCache.get(parsed) || parsed.previewDataUrl;
    lightbox.hidden = false;
    document.body.classList.add("fdx-lightbox-open");
    $("fedex-label-lightbox-close").focus();

    if (!largePreviewCache.has(parsed) && parsed.previewPage) {
      lightboxLoading.hidden = false;
      try {
        const width = Math.min(Math.max(window.innerWidth * 0.9, 900), 1600);
        const url = await global.FedexParser.renderLabelPreview(parsed.previewPage, width, {
          trim: Boolean(parsed.previewTrim),
        });
        largePreviewCache.set(parsed, url);
        if (!lightbox.hidden && currentParsed === parsed) lightboxImg.src = url;
      } catch (err) {
        console.error("Large label render failed, keeping the thumbnail:", err);
      } finally {
        lightboxLoading.hidden = true;
      }
    }
  }

  function closeLabelLightbox() {
    const lightbox = $("fedex-label-lightbox");
    if (!lightbox || lightbox.hidden) return;
    lightbox.hidden = true;
    document.body.classList.remove("fdx-lightbox-open");
    if (lightboxReturnFocus && lightboxReturnFocus.focus) lightboxReturnFocus.focus();
  }

  // ---------- Form validation & submission ----------
  function missingRequiredFields() {
    const required = [["fedex-f-project", "Project"]];
    if (currentParsed && currentParsed.isManual) {
      required.push(
        ["fedex-f-carrier", "Carrier"],
        ["fedex-f-tracking-number", "Tracking number"],
        ["fedex-f-ship-date", "Ship date"],
        ["fedex-f-ship-scope", "Shipment type"],
        ["fedex-f-price", "Price"]
      );
    }
    const missing = [];
    for (const [id, label] of required) {
      const el = $(id);
      const empty = String(el.value || "").trim() === "";
      el.classList.toggle("fdx-field-missing", empty);
      if (empty) missing.push({ el, label });
    }
    return missing;
  }

  function splitTrackingList(v) {
    if (v === null || v === undefined) return [];
    return String(v)
      .split(/[,;\n]+/)
      .map((s) => s.replace(/\s+/g, ""))
      .filter(Boolean);
  }

  function parseWeightField(raw, fallbackUnit) {
    const s = String(raw || "").trim();
    if (!s) return { value: null, unit: null };
    const m = /^([\d]+(?:\.\d+)?|\.\d+)\s*(LBS?|KGS?)?\b/i.exec(s);
    if (!m) return undefined;
    const unit = m[2] ? m[2].toUpperCase().replace(/S$/, "") : fallbackUnit || null;
    return { value: parseFloat(m[1]), unit };
  }

  function shipmentPayload(record) {
    return {
      trackingNumber: record.trackingNumber,
      shipDate: record.shipDate,
      service: record.service,
      destCountry: record.destCountry,
      isInternational: record.isInternational,
      isMultiPiece: record.isMultiPiece,
      pieceCount: record.pieceCount,
      pieceTrackingNumbers: record.pieceTrackingNumbers,
      totalWeight: record.totalWeight,
      totalWeightUnit: record.totalWeightUnit,
      reference: record.reference,
      invoicePoDept: record.invoicePoDept,
      senderName: record.senderName,
      senderAddress: record.senderAddress,
      senderPhone: record.senderPhone,
      recipientName: record.recipientName,
      recipientAddress: record.recipientAddress,
      recipientPhone: record.recipientPhone,
      project: record.project,
      price: record.price,
      notes: record.notes,
      parseStatus: record.parseStatus,
      sourceFile: record.sourceFile,
      submittedBy: record.submittedBy,
      carrier: record.carrier || "FedEx",
      shipScope: scopeToExcel(record.shipScope),
    };
  }

  // Never automatically retries on 504/408 (or any other error): Power Automate
  // may still have written the row, so automatic retries risk duplicate rows.
  async function syncRecordToExcel(record) {
    if (!FEDEX_WRITE_URL) {
      record.syncStatus = "unconfigured";
      renderLog();
      return;
    }
    record.syncStatus = "syncing";
    renderLog();
    try {
      const res = await flowFetch(FEDEX_WRITE_URL, { method: "POST", json: shipmentPayload(record) });
      if (!res.ok) {
        if (res.status === 504 || res.status === 408) {
          showToast(
            `Sync timed out (HTTP ${res.status}). Excel may still have saved this row — click Refresh before retrying.`,
            { type: "error", duration: 8000 }
          );
        }
        throw new Error(`Flow responded ${res.status}`);
      }
      const data = await res.json().catch(() => ({}));
      const rejected = bodyRejected(data);
      if (rejected) throw rejected;
      if (data && data.id) record.id = data.id;
      record.syncStatus = "synced";
    } catch (err) {
      if (err && err.unauthorized) {
        // Kept on this screen as "failed"; the label is not lost.
        showToast(KEY_TOAST.replace("Nothing was changed.", "This label is kept here but not saved to Excel yet."), { type: "error", duration: 9000 });
      } else {
        console.error("Sync to Excel failed:", err);
      }
      record.syncStatus = "failed";
    }
    renderLog();
  }

  async function deleteRecordFromExcel(record) {
    const res = await flowFetch(FEDEX_DELETE_URL, { method: "POST", json: { id: record.id } });
    if (!res.ok) throw new Error(`Delete flow responded ${res.status}`);
    const data = await res.json().catch(() => null);
    const rejected = bodyRejected(data);
    if (rejected) throw rejected;
  }

  // ---------- History (read from Excel by header name) ----------
  function normalizeHistoryRow(row) {
    return {
      id: colVal(row, "id"),
      ts: colVal(row, "ts"),
      trackingNumber: toStr(colVal(row, "trackingNumber")),
      shipDate: normalizeShipDate(colVal(row, "shipDate")),
      service: toStr(colVal(row, "service")),
      destCountry: toStr(colVal(row, "destCountry")),
      isInternational: toBool(colVal(row, "isInternational")),
      carrier: toStr(colVal(row, "carrier")).trim() || "FedEx",
      shipScope:
        scopeFromExcel(colVal(row, "shipScope")) || scopeFromBool(toBool(colVal(row, "isInternational"))),
      isMultiPiece: toBool(colVal(row, "isMultiPiece")),
      pieceCount: toNumOrNull(colVal(row, "pieceCount")) ?? 1,
      pieceTrackingNumbers: toStrOrNull(colVal(row, "pieceTrackingNumbers")),
      totalWeight: toNumOrNull(colVal(row, "totalWeight")),
      totalWeightUnit: toStrOrNull(colVal(row, "totalWeightUnit")),
      reference: toStrOrNull(colVal(row, "reference")),
      invoicePoDept: toStrOrNull(colVal(row, "invoicePoDept")),
      senderName: toStr(colVal(row, "senderName")),
      senderAddress: toStr(colVal(row, "senderAddress")),
      senderPhone: toStr(colVal(row, "senderPhone")),
      recipientName: toStr(colVal(row, "recipientName")),
      recipientAddress: toStr(colVal(row, "recipientAddress")),
      recipientPhone: toStr(colVal(row, "recipientPhone")),
      project: toStr(colVal(row, "project")),
      price: toNumOrNull(colVal(row, "price")),
      notes: toStr(colVal(row, "notes")),
      parseStatus:
        !toStr(colVal(row, "parseStatus")).trim() ||
        toStr(colVal(row, "parseStatus")).trim().toLowerCase() === "ok"
          ? "ok"
          : "needsReview",
      sourceFile: toStr(colVal(row, "sourceFile")),
      submittedBy: toStrOrNull(colVal(row, "submittedBy")),
      syncStatus: "synced",
    };
  }

  async function fetchShipmentHistory() {
    const res = await flowFetch(FEDEX_READ_URL);
    if (!res.ok) throw new Error(`History flow responded ${res.status}`);
    const payload = await res.json();
    const rejected = bodyRejected(payload);
    if (rejected) throw rejected;
    const rows = Array.isArray(payload) ? payload : Array.isArray(payload && payload.shipments) ? payload.shipments : null;
    if (!rows) throw new Error("History flow didn't return an array");
    return rows.map(normalizeHistoryRow);
  }

  async function refreshHistoryFromExcel({ silent = false } = {}) {
    const statusNote = $("fedex-history-status-note");
    if (!FEDEX_READ_URL) {
      if (statusNote) statusNote.textContent = "History isn't connected to Excel yet.";
      return false;
    }
    if (!silent && statusNote) statusNote.textContent = "Loading history from Excel…";
    try {
      historyUnauthorized = false;
      const fresh = await fetchShipmentHistory();
      const freshIds = new Set(fresh.map((r) => r.id).filter(Boolean));
      const freshTracking = new Set(fresh.map((r) => r.trackingNumber).filter(Boolean));
      const pending = shipmentHistory.filter(
        (r) =>
          r.syncStatus !== "synced" &&
          !(r.id && freshIds.has(r.id)) &&
          !(r.trackingNumber && freshTracking.has(r.trackingNumber))
      );
      shipmentHistory.length = 0;
      shipmentHistory.push(...fresh, ...pending);
      populateProjectDropdowns();
      if (statusNote) {
        statusNote.textContent = `Synced with Excel as of ${new Date().toLocaleTimeString()}.`;
      }
      return true;
    } catch (err) {
      // Whatever is already on screen stays exactly as it is: a failed or
      // rejected read never replaces or empties shipmentHistory.
      if (err && err.unauthorized) {
        historyUnauthorized = true;
        historyInitialFetchStarted = false; // let the next tab visit / key entry retry
        if (statusNote) {
          statusNote.textContent = "Access key missing or wrong — history not loaded. Enter the key under the header, then press Refresh.";
        }
        return false;
      }
      console.error("Loading history from Excel failed:", err);
      if (statusNote) {
        statusNote.textContent = "Couldn't load history from Excel just now — showing what's already loaded.";
      }
      return false;
    }
  }

  // ---------- Review pill & sync pill ----------
  const REVIEW_FIELDS = [
    ["trackingNumber", "Tracking number"],
    ["shipDate", "Ship date"],
    ["service", "Service"],
    ["destCountry", "Destination country"],
    ["totalWeight", "Weight"],
    ["senderName", "Sender name"],
    ["senderAddress", "Sender address"],
    ["recipientName", "Recipient name"],
    ["recipientAddress", "Recipient address"],
  ];

  function isBlank(v) {
    return v === null || v === undefined || (typeof v === "number" ? isNaN(v) : String(v).trim() === "");
  }

  function trackingLooksDamaged(v) {
    const s = String(v || "").trim();
    return /^\d(?:\.\d+)?e\+\d+$/i.test(s);
  }

  function reviewIssues(r) {
    const issues = [];
    if (trackingLooksDamaged(r.trackingNumber)) {
      issues.push("Tracking number was rounded by Excel (too long for a number cell) — retype it as text (trackingNumber)");
    }
    for (const [col, label] of REVIEW_FIELDS) {
      if (isBlank(r[col])) issues.push(`${label} is blank (${col})`);
    }
    if (!isBlank(r.totalWeight) && isBlank(r.totalWeightUnit)) issues.push("Weight unit is blank (totalWeightUnit)");
    if (r.isMultiPiece && isBlank(r.pieceTrackingNumbers)) {
      issues.push("Multi-piece, but no piece tracking numbers (pieceTrackingNumbers)");
    }
    return issues;
  }

  function reviewPill(r) {
    const issues = reviewIssues(r);
    const lines = issues.length
      ? ["Needs detail:", ...issues.map((i) => `• ${i}`), "", "Fix in the Shipments tab, then set parseStatus to ok."]
      : ["Flagged when added, but nothing looks blank now.", "Set parseStatus to ok in the Shipments tab to clear."];
    const count = issues.length ? ` <span class="fdx-review-count">${issues.length}</span>` : "";
    return `<span class="fdx-pill fdx-pill-review fdx-review-tip" tabindex="0" data-tip="${escapeAttr(lines.join("\n"))}" aria-label="${escapeAttr(lines.join(" "))}">Review${count}</span>`;
  }

  function syncStatusCell(status, idx) {
    switch (status) {
      case "synced":
        return '<span class="fdx-pill fdx-pill-ok">Synced</span>';
      case "syncing":
        return '<span class="fdx-pill fdx-pill-muted">Syncing…</span>';
      case "failed":
        return `<span class="fdx-pill fdx-pill-error">Failed</span> <button class="fdx-linklike-pill" type="button" data-retry-idx="${idx}">retry</button>`;
      case "unconfigured":
        return '<span class="fdx-pill fdx-pill-muted" title="No Power Automate flow URL configured yet">Not connected</span>';
      default:
        return "—";
    }
  }

  function trackingLink(trackingNumber, carrier) {
    if (!trackingNumber) return "—";
    if (trackingLooksDamaged(trackingNumber)) {
      return `<span class="fdx-tracking-damaged" title="Rounded by Excel — retype it as text in the Shipments tab">${escapeHtml(trackingNumber)}</span>${carrier ? `<div class="fdx-carrier-note">${escapeHtml(carrier)}</div>` : ""}`;
    }
    if (carrier && !/^fedex$/i.test(String(carrier).trim())) {
      return `${escapeHtml(trackingNumber)}<div class="fdx-carrier-note">${escapeHtml(carrier)}</div>`;
    }
    const url = `https://www.fedex.com/fedextrack/?trknbr=${encodeURIComponent(trackingNumber)}`;
    return `<a href="${url}" target="_blank" rel="noopener">${escapeHtml(trackingNumber)}</a>`;
  }

  // ---------- Shipment history table ----------
  function renderLog() {
    const body = $("fedex-log-table-body");
    const emptyRow = $("fedex-log-empty-row");
    const pagination = $("fedex-log-pagination");
    if (!body || !emptyRow || !pagination) return;

    emptyRow.textContent = historyLoadedOnce ? "No shipments yet." : "Loading shipments from Excel…";
    body.innerHTML = "";

    if (!shipmentHistory.length) {
      emptyRow.hidden = false;
      pagination.hidden = true;
      return;
    }
    emptyRow.hidden = true;

    const sorted = [...shipmentHistory].sort((a, b) => (b.ts || "").localeCompare(a.ts || ""));
    const pageCount = Math.max(1, Math.ceil(sorted.length / LOG_PAGE_SIZE));
    logPage = Math.min(logPage, pageCount - 1);
    const pageRows = sorted.slice(logPage * LOG_PAGE_SIZE, logPage * LOG_PAGE_SIZE + LOG_PAGE_SIZE);

    for (const r of pageRows) {
      const tr = document.createElement("tr");
      const destPill = scopePill(r);
      const statusPill =
        r.parseStatus === "ok" && !trackingLooksDamaged(r.trackingNumber)
          ? '<span class="fdx-pill fdx-pill-ok">OK</span>'
          : reviewPill(r);
      const priceStr = r.price != null && !isNaN(r.price) ? `$${r.price.toFixed(2)}` : "—";
      const multiBadge = r.isMultiPiece ? ` <span class="fdx-pill fdx-pill-muted">×${r.pieceCount}</span>` : "";
      const noteMark = String(r.notes || "").trim()
        ? ` <span class="fdx-note-mark" title="Has a note — click the row to read it" aria-label="Has a note">📝</span>`
        : "";
      const idx = shipmentHistory.indexOf(r);
      const syncCell = syncStatusCell(r.syncStatus, idx);

      tr.innerHTML = `
        <td>${trackingLink(r.trackingNumber, r.carrier)}${multiBadge}${noteMark}</td>
        <td>${escapeHtml(r.shipDate || "—")}</td>
        <td>${escapeHtml(r.service || "—")}</td>
        <td>${destPill} ${escapeHtml(r.destCountry || "")}</td>
        <td>${escapeHtml(r.project)}</td>
        <td>${escapeHtml(r.submittedBy || "—")}</td>
        <td>${priceStr}</td>
        <td>${statusPill}</td>
        <td>${syncCell}</td>
        <td><button class="fdx-icon-btn fdx-log-delete-btn" type="button" data-idx="${idx}" title="Delete this shipment from the log">🗑</button></td>
      `;
      tr.className = "fdx-log-row";
      tr.tabIndex = 0;
      tr.title = "Click for a quick overview";
      rowRecords.set(tr, r);
      body.appendChild(tr);
    }

    pagination.hidden = pageCount <= 1;
    $("fedex-log-page-info").textContent = `Page ${logPage + 1} of ${pageCount}`;
    $("fedex-log-prev-page").disabled = logPage === 0;
    $("fedex-log-next-page").disabled = logPage >= pageCount - 1;
  }

  async function requestDeleteLogEntry(idx) {
    const r = shipmentHistory[idx];
    if (!r) return;
    const label = `${r.trackingNumber || "(no tracking #)"} — ${r.project || "no project"}`;
    const canDeleteFromExcel = Boolean(r.id && FEDEX_DELETE_URL);

    const confirmed = await showConfirm({
      title: canDeleteFromExcel ? "Permanently delete this shipment?" : "Remove this shipment?",
      message: canDeleteFromExcel
        ? `This permanently deletes the row from the shared Shipments tab in Excel, for everyone. There's no undo.\n\n${label}`
        : `This row hasn't finished syncing to Excel yet, so it'll just be removed from this list.\n\n${label}`,
      confirmLabel: canDeleteFromExcel ? "Delete permanently" : "Remove",
      danger: true,
    });
    if (!confirmed) return;

    const removeLocally = () => {
      let i = shipmentHistory.indexOf(r);
      if (i === -1 && r.id) i = shipmentHistory.findIndex((x) => x.id === r.id);
      if (i !== -1) shipmentHistory.splice(i, 1);
    };

    if (!canDeleteFromExcel) {
      removeLocally();
      renderLog();
      renderExpenses();
      return;
    }

    try {
      await deleteRecordFromExcel(r);
      removeLocally();
      renderLog();
      renderExpenses();
      showToast("Shipment permanently deleted from Excel.", { type: "success" });
    } catch (err) {
      if (err && err.unauthorized) {
        showToast(KEY_TOAST, { type: "error", duration: 9000 });
      } else {
        console.error("Delete from Excel failed:", err);
        showToast("Couldn't delete that row from Excel — nothing was removed. Try again.", { type: "error" });
      }
    }
  }

  // ---------- Shipment overview modal ----------
  function ovText(v, fallback = "—") {
    const s = v === null || v === undefined ? "" : String(v).trim();
    return s ? escapeHtml(s) : `<span class="fdx-ov-empty">${fallback}</span>`;
  }

  function ovParty(role, name, address, phone, country) {
    return `
      <div class="fdx-ov-party">
        <div class="fdx-ov-role">${role}</div>
        <div class="fdx-ov-name">${ovText(name, "No name")}</div>
        <div class="fdx-ov-addr">${ovText(address, "No address")}</div>
        ${phone ? `<div class="fdx-ov-phone">📞 ${escapeHtml(phone)}</div>` : ""}
        ${country ? `<div class="fdx-ov-country">${escapeHtml(country)}</div>` : ""}
      </div>`;
  }

  function openShipmentOverview(r) {
    const overview = $("fedex-shipment-overview");
    overviewReturnFocus = document.activeElement;
    const scope = rowScope(r);
    const travel = scope === "domestic" ? "🚚" : "✈️";
    const carrier = r.carrier || "FedEx";
    const priceStr = r.price != null && !isNaN(r.price) ? `$${Number(r.price).toFixed(2)}` : null;
    const weightStr =
      r.totalWeight != null && !isNaN(r.totalWeight) ? `${r.totalWeight} ${r.totalWeightUnit || ""}`.trim() : null;
    const pieces = r.isMultiPiece
      ? `${r.pieceCount} boxes${r.pieceTrackingNumbers ? ` · ${r.pieceTrackingNumbers}` : ""}`
      : "1 box";
    const facts = [
      ["Carrier", carrier],
      ["Service", r.service],
      ["Ship date", r.shipDate],
      ["Shipment type", SCOPE_LABELS[scope]],
      ["Weight", weightStr],
      ["Pieces", pieces],
      ["Project", r.project],
      ["Price", priceStr],
      ["Submitted by", r.submittedBy],
      ["Reference", r.reference],
      ["Invoice / PO / Dept", r.invoicePoDept],
      ["Source file", r.sourceFile],
    ];
    const note = String(r.notes || "").trim();

    $("fedex-ov-title").innerHTML = `${
      r.trackingNumber ? escapeHtml(r.trackingNumber) : "No tracking #"
    } <span class="fdx-ov-sub">${escapeHtml(carrier)}</span>`;
    $("fedex-ov-pills").innerHTML = scopePill(r);
    $("fedex-ov-body").innerHTML = `
      <div class="fdx-ov-route">
        ${ovParty("From", r.senderName, r.senderAddress, r.senderPhone, "")}
        <div class="fdx-ov-arrow" aria-hidden="true">
          <span class="fdx-ov-line"></span><span class="fdx-ov-icon">${travel}</span><span class="fdx-ov-line"></span>
          <div class="fdx-ov-arrow-label">${ovText(r.service, carrier)}${r.shipDate ? `<br>${escapeHtml(r.shipDate)}` : ""}</div>
        </div>
        ${ovParty("To", r.recipientName, r.recipientAddress, r.recipientPhone, r.destCountry)}
      </div>
      <dl class="fdx-ov-facts">
        ${facts.map(([k, v]) => `<div><dt>${k}</dt><dd>${ovText(v)}</dd></div>`).join("")}
      </dl>
      <div class="fdx-ov-notes">
        <div class="fdx-ov-role">📝 Notes</div>
        ${note ? `<p>${escapeHtml(note)}</p>` : `<p class="fdx-ov-empty">No notes for this shipment.</p>`}
      </div>`;
    overview.hidden = false;
    document.body.classList.add("fdx-lightbox-open");
    $("fedex-ov-close").focus();
  }

  function closeShipmentOverview() {
    const overview = $("fedex-shipment-overview");
    if (!overview || overview.hidden) return;
    overview.hidden = true;
    document.body.classList.remove("fdx-lightbox-open");
    if (overviewReturnFocus && overviewReturnFocus.focus) overviewReturnFocus.focus();
  }

  // ---------- Expenses by Project ----------
  function getFilteredLog() {
    const project = $("fedex-exp-project").value;
    const submittedBy = $("fedex-exp-submitted-by").value;
    const destination = $("fedex-exp-destination").value;
    const dateFrom = $("fedex-exp-date-from").value;
    const dateTo = $("fedex-exp-date-to").value;

    return shipmentHistory.filter((r) => {
      if (project && r.project !== project) return false;
      if (submittedBy && r.submittedBy !== submittedBy) return false;
      if (destination && rowScope(r) !== destination) return false;
      if (dateFrom && r.shipDate && r.shipDate < dateFrom) return false;
      if (dateTo && r.shipDate && r.shipDate > dateTo) return false;
      return true;
    });
  }

  function renderExpenses() {
    const filtered = getFilteredLog();

    let total = 0;
    let priced = 0;
    for (const r of filtered) {
      if (r.price != null && !isNaN(r.price)) {
        total += r.price;
        priced++;
      }
    }
    $("fedex-exp-summary").innerHTML = `$${total.toFixed(
      2
    )} <span class="fdx-exp-summary-sub">across ${filtered.length} shipment${
      filtered.length === 1 ? "" : "s"
    }${priced < filtered.length ? ` (${filtered.length - priced} without a price yet)` : ""}</span>`;

    const rollup = new Map();
    for (const r of filtered) {
      const key = r.project || "(no project)";
      if (!rollup.has(key)) rollup.set(key, { count: 0, total: 0 });
      const entry = rollup.get(key);
      entry.count++;
      if (r.price != null && !isNaN(r.price)) entry.total += r.price;
    }
    const rollupBody = $("fedex-exp-rollup-body");
    const rollupEmpty = $("fedex-exp-rollup-empty");
    rollupBody.innerHTML = "";
    const rollupRows = [...rollup.entries()].sort((a, b) => b[1].total - a[1].total);
    if (!rollupRows.length) {
      rollupEmpty.hidden = false;
    } else {
      rollupEmpty.hidden = true;
      for (const [project, entry] of rollupRows) {
        const avg = entry.count ? entry.total / entry.count : 0;
        const tr = document.createElement("tr");
        tr.innerHTML = `
          <td>${escapeHtml(project)}</td>
          <td>${entry.count}</td>
          <td>$${entry.total.toFixed(2)}</td>
          <td>$${avg.toFixed(2)}</td>
        `;
        rollupBody.appendChild(tr);
      }
    }

    const detailBody = $("fedex-exp-detail-body");
    const detailEmpty = $("fedex-exp-detail-empty");
    detailBody.innerHTML = "";
    if (!filtered.length) {
      detailEmpty.hidden = false;
    } else {
      detailEmpty.hidden = true;
      for (const r of filtered) {
        const destPill = scopePill(r);
        const priceStr = r.price != null && !isNaN(r.price) ? `$${r.price.toFixed(2)}` : "—";
        const multiBadge = r.isMultiPiece ? ` <span class="fdx-pill fdx-pill-muted">×${r.pieceCount}</span>` : "";
        const tr = document.createElement("tr");
        tr.innerHTML = `
          <td>${trackingLink(r.trackingNumber, r.carrier)}${multiBadge}</td>
          <td>${escapeHtml(r.shipDate || "—")}</td>
          <td>${escapeHtml(r.project)}</td>
          <td>${escapeHtml(r.submittedBy || "—")}</td>
          <td>${destPill}</td>
          <td>${priceStr}</td>
        `;
        detailBody.appendChild(tr);
      }
    }
  }

  // ---------- Event wiring & initialization ----------
  function ensureInitialHistoryLoad() {
    if (historyInitialFetchStarted) return;
    historyInitialFetchStarted = true;
    refreshHistoryFromExcel().then(() => {
      historyLoadedOnce = true;
      renderLog();
      renderExpenses();
    });
  }

  function init(options) {
    if (initialized) return;
    initialized = true;
    if (options && typeof options.getCurrentUser === "function") {
      getCurrentUser = options.getCurrentUser;
    }
    if (options && typeof options.getLookups === "function") {
      getLookups = options.getLookups;
    }

    $("fedex-tab-btn-log").addEventListener("click", () => switchSubTab("log"));
    $("fedex-tab-btn-expenses").addEventListener("click", () => switchSubTab("expenses"));

    const dropzone = $("fedex-dropzone");
    const fileInput = $("fedex-file-input");

    $("fedex-browse-link").addEventListener("click", (e) => {
      e.stopPropagation();
      fileInput.click();
    });
    dropzone.addEventListener("click", (e) => {
      if (e.target.id !== "fedex-file-input") fileInput.click();
    });
    ["dragenter", "dragover"].forEach((evt) =>
      dropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        dropzone.classList.add("dragover");
      })
    );
    ["dragleave", "drop"].forEach((evt) =>
      dropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        dropzone.classList.remove("dragover");
      })
    );
    dropzone.addEventListener("drop", (e) => {
      const file = e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) handleFile(file);
    });
    fileInput.addEventListener("change", (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) handleFile(file);
    });

    // Lightbox events
    const lightbox = $("fedex-label-lightbox");
    const lightboxStage = $("fedex-label-lightbox-stage");
    $("fedex-label-preview-btn").addEventListener("click", openLabelLightbox);
    $("fedex-label-lightbox-close").addEventListener("click", closeLabelLightbox);
    $("fedex-label-lightbox-zoom").addEventListener("click", () =>
      setLightboxZoom(!lightboxStage.classList.contains("zoomed"))
    );
    $("fedex-label-lightbox-img").addEventListener("click", () =>
      setLightboxZoom(!lightboxStage.classList.contains("zoomed"))
    );
    lightbox.addEventListener("click", (e) => {
      if (e.target === lightbox || e.target === lightboxStage) closeLabelLightbox();
    });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && !lightbox.hidden) closeLabelLightbox();
    });

    // Confirm form events
    $("fedex-discard-btn").addEventListener("click", advanceQueue);
    ["input", "change"].forEach((evt) =>
      $("fedex-confirm-card").addEventListener(evt, (e) => {
        if (e.target.classList && String(e.target.value || "").trim()) {
          e.target.classList.remove("fdx-field-missing");
        }
      })
    );

    $("fedex-add-to-log-btn").addEventListener("click", async () => {
      if (!currentParsed) return;
      const missing = missingRequiredFields();
      if (missing.length) {
        showToast(`Fill in before adding: ${missing.map((m) => m.label).join(", ")}.`, { type: "error" });
        missing[0].el.focus();
        return;
      }
      const project = $("fedex-f-project").value;
      const trackingNumber = $("fedex-f-tracking-number").value.trim();

      const addBtn = $("fedex-add-to-log-btn");
      const originalLabel = addBtn.textContent;
      addBtn.disabled = true;
      addBtn.textContent = "Checking for duplicates…";
      try {
        if (FEDEX_READ_URL) await refreshHistoryFromExcel({ silent: true });
        if (historyUnauthorized) {
          // Can't check for duplicates without the history, so don't add anything blind.
          showToast(KEY_TOAST, { type: "error", duration: 9000 });
          return;
        }

        const pieceField = $("fedex-f-piece-tracking-numbers").value;
        const incoming = [trackingNumber, ...splitTrackingList(pieceField)].filter(Boolean);
        const existing = new Set();
        for (const r of shipmentHistory) {
          if (r.trackingNumber) existing.add(r.trackingNumber);
          for (const t of splitTrackingList(r.pieceTrackingNumbers)) existing.add(t);
        }
        const dup = incoming.find((t) => existing.has(t));
        if (dup) {
          const which = dup === trackingNumber ? "Tracking #" : "Piece tracking #";
          showToast(`${which} ${dup} is already in the shipment history — not adding it again.`, { type: "error" });
          return;
        }

        const weight = parseWeightField($("fedex-f-weight").value, currentParsed.totalWeightUnit);
        if (weight === undefined) {
          showToast('Weight should start with a number, e.g. "12.5 LB" — or clear it.', { type: "error" });
          return;
        }

        const user = getCurrentUser();
        const shipScope = $("fedex-f-ship-scope").value;
        const priceRaw = $("fedex-f-price").value;
        const record = {
          trackingNumber,
          shipDate: $("fedex-f-ship-date").value,
          service: $("fedex-f-service").value,
          destCountry: $("fedex-f-dest-country").value.trim().toUpperCase(),
          carrier: $("fedex-f-carrier").value.trim() || null,
          shipScope: shipScope || null,
          isInternational: shipScope ? shipScope !== "domestic" : currentParsed.isInternational,
          isMultiPiece: currentParsed.isMultiPiece,
          pieceCount: currentParsed.pieceCount,
          pieceTrackingNumbers: $("fedex-f-piece-tracking-numbers").value || null,
          totalWeight: weight.value,
          totalWeightUnit: weight.unit,
          reference: $("fedex-f-reference").value || null,
          invoicePoDept: $("fedex-f-inv-po-dept").value || null,
          senderName: $("fedex-f-sender-name").value,
          senderAddress: $("fedex-f-sender-address").value,
          senderPhone: $("fedex-f-sender-phone").value,
          recipientName: $("fedex-f-recipient-name").value,
          recipientAddress: $("fedex-f-recipient-address").value,
          recipientPhone: $("fedex-f-recipient-phone").value,
          project,
          price: priceRaw ? parseFloat(priceRaw) : null,
          notes: $("fedex-f-notes").value,
          parseStatus: currentParsed.parseStatus,
          sourceFile: currentParsed.sourceFile,
          submittedBy: user ? user.name || user.login : null,
          ts: new Date().toISOString(),
        };
        record.syncStatus = FEDEX_WRITE_URL ? "syncing" : "unconfigured";

        shipmentHistory.push(record);
        logPage = 0;
        renderLog();
        renderExpenses();

        if (FEDEX_WRITE_URL) syncRecordToExcel(record);

        advanceQueue();
      } finally {
        addBtn.disabled = false;
        addBtn.textContent = originalLabel;
      }
    });

    // History table & pagination events
    $("fedex-history-refresh-btn").addEventListener("click", async () => {
      await refreshHistoryFromExcel();
      historyLoadedOnce = true;
      logPage = 0;
      renderLog();
      renderExpenses();
    });

    $("fedex-log-prev-page").addEventListener("click", () => {
      logPage = Math.max(0, logPage - 1);
      renderLog();
    });
    $("fedex-log-next-page").addEventListener("click", () => {
      logPage++;
      renderLog();
    });

    const logBody = $("fedex-log-table-body");
    logBody.addEventListener("click", (e) => {
      const deleteBtn = e.target.closest(".fdx-log-delete-btn");
      if (deleteBtn) {
        requestDeleteLogEntry(parseInt(deleteBtn.dataset.idx, 10));
        return;
      }
      const retryBtn = e.target.closest("[data-retry-idx]");
      if (retryBtn) {
        const r = shipmentHistory[parseInt(retryBtn.dataset.retryIdx, 10)];
        if (r) syncRecordToExcel(r);
        return;
      }
      if (e.target.closest("a, button, .fdx-review-tip")) return;
      const tr = e.target.closest("tr.fdx-log-row");
      if (tr && rowRecords.has(tr)) openShipmentOverview(rowRecords.get(tr));
    });
    logBody.addEventListener("keydown", (e) => {
      if (e.key !== "Enter" || !e.target.matches("tr.fdx-log-row")) return;
      e.preventDefault();
      if (rowRecords.has(e.target)) openShipmentOverview(rowRecords.get(e.target));
    });

    // Overview modal events
    const overview = $("fedex-shipment-overview");
    $("fedex-ov-close").addEventListener("click", closeShipmentOverview);
    overview.addEventListener("click", (e) => {
      if (e.target === overview) closeShipmentOverview();
    });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && !overview.hidden) closeShipmentOverview();
    });

    // Expenses filter events
    [
      "fedex-exp-project",
      "fedex-exp-submitted-by",
      "fedex-exp-destination",
      "fedex-exp-date-from",
      "fedex-exp-date-to",
    ].forEach((id) => {
      $(id).addEventListener("input", renderExpenses);
      $(id).addEventListener("change", renderExpenses);
    });

    $("fedex-exp-clear-filters").addEventListener("click", () => {
      $("fedex-exp-project").value = "";
      $("fedex-exp-submitted-by").value = "";
      $("fedex-exp-destination").value = "";
      $("fedex-exp-date-from").value = "";
      $("fedex-exp-date-to").value = "";
      renderExpenses();
    });

    // Kick off initial history load
    ensureInitialHistoryLoad();
  }

  function onTabShown() {
    if (getLookups) {
      const lu = getLookups();
      if (lu) syncLookups(lu.credentials, lu.buckets, lu.archived);
    }
    ensureInitialHistoryLoad();
    renderLog();
    if (!$("fedex-tab-expenses").hidden) renderExpenses();
  }

  // Called by index.html after a new access key is saved: re-read history if
  // the last read was turned away.
  function onAccessKeyChanged() {
    if (!initialized || !historyUnauthorized) return;
    refreshHistoryFromExcel({ silent: true }).then((okLoad) => {
      if (okLoad) {
        historyLoadedOnce = true;
        renderLog();
        renderExpenses();
      }
    });
  }

  global.FedexTracker = {
    init,
    syncLookups,
    onTabShown,
    onAccessKeyChanged,
  };
})(window);
