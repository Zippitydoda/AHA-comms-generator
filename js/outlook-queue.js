/* KHC Communication Merge Studio — Step 4B: Outlook Draft & Delay-Send Queue UI & Export */

function makeQueueOverrideKey(schoolIdx, templateId) {
  return `${schoolIdx}::${templateId}`;
}

function getEffectiveOutlookTemplates() {
  return getOrderedTemplates({ includeDisabledGroups: true }).filter((tmpl) =>
    state.outlookQueue.selectedTemplateIds.has(tmpl.id)
  );
}

function syncOutlookTemplateSelectionDefaults() {
  const allTemplates = getOrderedTemplates({ includeDisabledGroups: true });
  const existingIds = new Set(allTemplates.map((t) => t.id));

  for (const tid of Array.from(state.outlookQueue.selectedTemplateIds)) {
    if (!existingIds.has(tid)) {
      state.outlookQueue.selectedTemplateIds.delete(tid);
      state.outlookQueue.initializedTemplateIds.delete(tid);
    }
  }

  // Auto-check Secretary Email templates on first discovery; leave user toggles intact afterward
  for (const tmpl of allTemplates) {
    if (!state.outlookQueue.initializedTemplateIds.has(tmpl.id)) {
      state.outlookQueue.initializedTemplateIds.add(tmpl.id);
      if (tmpl.category === "secretary") {
        state.outlookQueue.selectedTemplateIds.add(tmpl.id);
      }
    }
  }
}

function renderOutlookTemplateFilterChips() {
  const wrap = document.getElementById("outlookTemplateChipsWrap");
  const list = document.getElementById("outlookTemplateChipsList");
  if (!wrap || !list) return;

  const allTemplates = getOrderedTemplates({ includeDisabledGroups: true });
  if (allTemplates.length === 0) {
    wrap.classList.add("hidden");
    list.innerHTML = "";
    return;
  }

  wrap.classList.remove("hidden");
  list.innerHTML = allTemplates
    .map((tmpl) => {
      const checked = state.outlookQueue.selectedTemplateIds.has(tmpl.id);
      const shortName = formatChecklistShortLabel(tmpl.name).replace(/\.docx$/i, "");
      const catTag = tmpl.category === "secretary" ? "Sec" : tmpl.category === "school" ? "Pkg" : "Extra";
      return `
        <label class="outlook-chip ${checked ? "is-checked" : ""}" title="${escapeHtml(tmpl.name)}">
          <input type="checkbox" class="outlook-tmpl-filter-cb" data-tid="${escapeHtml(tmpl.id)}" ${checked ? "checked" : ""} />
          <span class="chip-cat chip-cat-${escapeHtml(tmpl.category)}">${catTag}</span>
          <span>${escapeHtml(shortName)}</span>
        </label>
      `;
    })
    .join("");
}

function buildCsvCell(val) {
  let s = String(val == null ? "" : val).replace(/\r?\n/g, " ");
  // Guard CSV formula injection when opened in Excel
  if (/^[=+\-@\t\r]/.test(s)) {
    s = `'${s}`;
  }
  return `"${s.replace(/"/g, '""')}"`;
}

function buildQueueSlug(item) {
  const datePart = item.sendDate ? sanitizeFilename(item.sendDate) : "undated";
  const schoolSlug = sanitizeFilename(item.schoolName || "school")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 36) || "school";
  const tmplSlug = sanitizeFilename((item.templateName || "email").replace(/\.docx$/i, ""))
    .toLowerCase()
    .replace(/template|school|fy\d{2}/gi, "")
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 36) || "email";
  return `${datePart}_${schoolSlug}_${tmplSlug}`;
}

function validateOutlookQueueItem(item, mode = state.outlookQueue.mode, nowMs = Date.now()) {
  const blockingErrors = [];
  const advisoryWarnings = [...(item.conversionWarnings || [])];

  const toParsed = parseEmailAddressList(item.to);
  if (toParsed.valid.length === 0) {
    blockingErrors.push("Missing To email");
  } else if (toParsed.invalid.length > 0) {
    blockingErrors.push(`Invalid To: ${toParsed.invalid.join(", ")}`);
  }

  const ccParsed = parseEmailAddressList(item.cc);
  if (ccParsed.invalid.length > 0) {
    blockingErrors.push(`Invalid CC: ${ccParsed.invalid.join(", ")}`);
  }

  if (!cleanStr(item.subject)) {
    blockingErrors.push("Blank Subject");
  }

  const scheduleInfo = buildUtcIsoFromLocalDateAndTime(
    item.sendDate,
    item.sendTime || state.outlookQueue.defaultSendTime,
    nowMs
  );

  if (item.sendDate && !scheduleInfo.utcIso) {
    blockingErrors.push("Invalid Send Date");
  } else if (mode === "schedule") {
    if (!scheduleInfo.utcIso) {
      blockingErrors.push("Missing Send Date");
    } else if (scheduleInfo.isPast) {
      blockingErrors.push("Past Date/Time");
    }
  } else if (scheduleInfo.isPast) {
    advisoryWarnings.push("Past Date/Time (Flow 2 will send immediately unless updated)");
  }

  return {
    isValid: blockingErrors.length === 0,
    blockingErrors,
    advisoryWarnings,
    toList: toParsed.valid,
    ccList: ccParsed.valid,
    scheduleInfo,
  };
}

function buildPowerAutomatePayloadForItem(item, mode = state.outlookQueue.mode, nowMs = Date.now()) {
  const validation = validateOutlookQueueItem(item, mode, nowMs);
  if (!validation.isValid) {
    throw new Error(
      `Cannot export "${item.schoolName} — ${item.templateName}": ${validation.blockingErrors.join("; ")}`
    );
  }

  const graphMessage = {
    subject: cleanStr(item.subject),
    body: {
      contentType: "HTML",
      content: item.htmlBody,
    },
    toRecipients: validation.toList.map((address) => ({
      emailAddress: { address },
    })),
    ccRecipients: validation.ccList.map((address) => ({
      emailAddress: { address },
    })),
  };

  if (validation.scheduleInfo.utcIso) {
    graphMessage.singleValueExtendedProperties = [
      {
        id: "SystemTime 0x3FEF",
        value: validation.scheduleInfo.utcIso,
      },
    ];
  }

  return {
    schemaVersion: 1,
    id: item.slug,
    mode: mode === "schedule" ? "schedule" : "draft",
    schoolName: item.schoolName,
    templateName: item.templateName,
    dateColumn: item.dateColUsed || item.dateCol || "",
    scheduledSendUtc: validation.scheduleInfo.utcIso,
    scheduledSendLocal: validation.scheduleInfo.localLabel || "",
    graphMessage,
    inlineAttachments: (item.inlineAttachments || []).map((att) => ({ ...att })),
  };
}

function resolveDefaultRecipientsForRow(row, recipientRole, ccVolunteer) {
  const commsEmails = parseEmailAddressList(row["Comms Email"]).valid;
  const volunteerEmails = parseEmailAddressList(row["Volunteer Email"]).valid;

  let toList = [];
  if (recipientRole === "volunteer") {
    toList = volunteerEmails.length > 0 ? volunteerEmails : commsEmails;
  } else {
    toList = commsEmails;
  }

  const ccList = [];
  if (ccVolunteer && volunteerEmails.length > 0) {
    const toLower = new Set(toList.map((addr) => addr.toLowerCase()));
    for (const vAddr of volunteerEmails) {
      if (!toLower.has(vAddr.toLowerCase())) {
        ccList.push(vAddr);
      }
    }
  }

  return {
    to: toList.join(", "),
    cc: ccList.join(", "),
  };
}

function lookupRowValueByHeaders(row, headerCandidates) {
  if (!row || !headerCandidates || headerCandidates.length === 0) {
    return { col: null, value: null };
  }
  const byNorm = new Map();
  for (const key of Object.keys(row)) {
    if (!key || key.startsWith("_")) continue;
    const norm = normalizeMergeKey(key);
    if (norm && !byNorm.has(norm)) byNorm.set(norm, key);
  }
  for (const candidate of headerCandidates) {
    if (!candidate) continue;
    if (candidate in row) {
      return { col: candidate, value: row[candidate] };
    }
    const matchedKey = byNorm.get(normalizeMergeKey(candidate));
    if (matchedKey) {
      return { col: matchedKey, value: row[matchedKey] };
    }
  }
  return { col: null, value: null };
}

function inferEmailMetaForTemplate(tmpl, row = null) {
  const fileName = tmpl ? tmpl.name : "";
  const rule = resolveTemplateRule(fileName);
  const dateCol = rule.dateCol || (tmpl && tmpl.dateCol) || null;
  const fallbackDateCol = rule.fallbackDateCol || null;
  let recipientRole = rule.role || "comms";

  if (Array.isArray(tmpl && tmpl.placeholders) && tmpl.placeholders.length > 0) {
    const norms = tmpl.placeholders.map((tok) => normalizeMergeKey(tok));
    if (norms.includes("volunteername") && !norms.includes("commsname")) {
      recipientRole = "volunteer";
    }
  }

  let dateColUsed = null;
  let isoDate = "";
  if (row) {
    const primary = dateCol ? lookupRowValueByHeaders(row, [dateCol]) : { col: null, value: null };
    const primaryIso = toIsoDateInputValue(primary.value);
    if (primaryIso) {
      isoDate = primaryIso;
      dateColUsed = primary.col || dateCol;
    } else if (fallbackDateCol) {
      const fb = lookupRowValueByHeaders(row, [fallbackDateCol]);
      const fbIso = toIsoDateInputValue(fb.value);
      if (fbIso) {
        isoDate = fbIso;
        dateColUsed = fb.col || fallbackDateCol;
      }
    }
  }

  let isAlreadySent = false;
  let sentColMatched = null;
  let sentLabel = "";
  if (row && rule.sentCols.length > 0) {
    const NEGATIVE_SENT_VALUES = new Set(["", "0", "false", "no", "n", "unsent", "pending"]);
    for (const candidate of rule.sentCols) {
      const found = lookupRowValueByHeaders(row, [candidate]);
      const str = cleanStr(found.value);
      if (str && !NEGATIVE_SENT_VALUES.has(str.toLowerCase())) {
        isAlreadySent = true;
        sentColMatched = found.col || candidate;
        sentLabel = `${sentColMatched}: ${str}`;
        break;
      }
    }
  }

  return {
    dateCol,
    fallbackDateCol,
    dateColUsed,
    isoDate,
    recipientRole,
    sentCols: rule.sentCols,
    isAlreadySent,
    sentColMatched,
    sentLabel,
  };
}

function setQueueItemOverride(itemId, field, value) {
  const ov = state.outlookQueue.userOverrides.get(itemId) || {};
  ov[field] = value;
  state.outlookQueue.userOverrides.set(itemId, ov);
}

async function buildQueueItemForSchoolTemplate({
  row,
  schoolIdx,
  mergeInfo,
  tmpl,
  usedSlugs,
  seq,
}) {
  const cache = await getOrCreateTemplateCache(tmpl);
  if (seq !== state.outlookQueue.buildSeq) return null;

  const docxBytes = await generateMergedDocx(tmpl.buf, mergeInfo, {
    previewFast: true,
    cachedTemplate: cache,
  });
  const emailDoc = await convertMergedDocxToEmail(docxBytes, {
    schoolName: mergeInfo.schoolName,
    templateName: tmpl.name,
  });
  if (seq !== state.outlookQueue.buildSeq) return null;

  const meta = inferEmailMetaForTemplate(tmpl, row);
  const defaultRecipients = resolveDefaultRecipientsForRow(
    row,
    meta.recipientRole,
    state.outlookQueue.ccVolunteer
  );
  const key = makeQueueOverrideKey(schoolIdx, tmpl.id);
  const ov = state.outlookQueue.userOverrides.get(key) || {};

  const item = {
    id: key,
    schoolIdx,
    templateId: tmpl.id,
    schoolName: mergeInfo.schoolName,
    templateName: tmpl.name,
    category: tmpl.category,
    recipientRole: meta.recipientRole,
    dateCol: meta.dateCol,
    dateColUsed: meta.dateColUsed,
    isAlreadySent: meta.isAlreadySent,
    sentLabel: meta.sentLabel,
    selected: ov.selected !== undefined ? Boolean(ov.selected) : !meta.isAlreadySent,
    to: ov.to !== undefined ? ov.to : defaultRecipients.to,
    cc: ov.cc !== undefined ? ov.cc : defaultRecipients.cc,
    subject: ov.subject !== undefined ? ov.subject : emailDoc.subject,
    sendDate: ov.sendDate !== undefined ? ov.sendDate : meta.isoDate,
    sendTime: ov.sendTime !== undefined ? ov.sendTime : state.outlookQueue.defaultSendTime,
    htmlBody: emailDoc.htmlBody,
    plainText: emailDoc.plainText,
    inlineAttachments: emailDoc.inlineAttachments,
    previewDataUris: emailDoc.previewDataUris,
    conversionWarnings: emailDoc.warnings,
  };

  item.slug = allocateUniqueKey(
    buildQueueSlug(item),
    usedSlugs,
    (base, suffix) => `${base}-${suffix}`,
    (s) => s
  );
  return item;
}

async function rebuildOutlookQueue({ resetOverrides = false } = {}) {
  syncOutlookTemplateSelectionDefaults();
  renderOutlookTemplateFilterChips();

  if (resetOverrides) {
    state.outlookQueue.userOverrides.clear();
  }

  const seq = ++state.outlookQueue.buildSeq;
  const selectedSchools = getSelectedSchoolEntries();
  const selectedTemplates = getEffectiveOutlookTemplates();

  if (selectedSchools.length === 0 || selectedTemplates.length === 0) {
    state.outlookQueue.isBuilding = false;
    state.outlookQueue.items = [];
    renderOutlookQueueSection();
    return [];
  }

  state.outlookQueue.isBuilding = true;
  renderOutlookQueueSection();

  try {
    const nextItems = [];
    const usedSlugs = new Set();

    for (const { row, schoolIdx } of selectedSchools) {
      const mergeInfo = buildReplacements(row, state.excelDateColumns);

      for (const tmpl of selectedTemplates) {
        if (seq !== state.outlookQueue.buildSeq) return state.outlookQueue.items;
        const item = await buildQueueItemForSchoolTemplate({
          row,
          schoolIdx,
          mergeInfo,
          tmpl,
          usedSlugs,
          seq,
        });
        if (!item) return state.outlookQueue.items;
        nextItems.push(item);
      }
    }

    if (seq !== state.outlookQueue.buildSeq) return state.outlookQueue.items;
    state.outlookQueue.items = nextItems;
    state.outlookQueue.isBuilding = false;
    renderOutlookQueueSection();
    return nextItems;
  } catch (err) {
    if (seq !== state.outlookQueue.buildSeq) return state.outlookQueue.items;
    console.error("Outlook queue build failed:", err);
    state.outlookQueue.isBuilding = false;
    renderOutlookQueueSection();
    showOutlookQueueStatus("err", `Could not build Outlook email queue: ${err.message || err}`);
    return [];
  }
}

function scheduleOutlookQueueRebuild(delayMs = 220) {
  if (state.outlookQueue.rebuildTimer) {
    clearTimeout(state.outlookQueue.rebuildTimer);
  }
  state.outlookQueue.rebuildTimer = setTimeout(() => {
    state.outlookQueue.rebuildTimer = null;
    rebuildOutlookQueue();
  }, delayMs);
}

function showOutlookQueueStatus(kind, message) {
  setStatusBanner("outlookQueueStatus", kind, message);
}

function clearOutlookQueueStatus() {
  setStatusBanner("outlookQueueStatus", "clear", "");
}

function updateOutlookRowValidationUi(item, tr) {
  if (!tr) return;
  const v = validateOutlookQueueItem(item, state.outlookQueue.mode);
  const pillCell = tr.querySelector(".outlook-status-cell");
  if (pillCell) {
    pillCell.innerHTML = buildOutlookStatusPillsHtml(item, v);
  }
  tr.classList.toggle("is-invalid-row", item.selected && !v.isValid);
  tr.classList.toggle("is-sent-row", item.isAlreadySent);
}

function buildOutlookStatusPillsHtml(item, validation) {
  const pills = [];
  if (item.isAlreadySent) {
    pills.push(
      `<span class="queue-pill queue-pill-sent" title="${escapeHtml(item.sentLabel)}">Already Sent</span>`
    );
  }
  if (!validation.isValid) {
    for (const err of validation.blockingErrors) {
      pills.push(`<span class="queue-pill queue-pill-err">${escapeHtml(err)}</span>`);
    }
  } else {
    const readyLabel =
      state.outlookQueue.mode === "schedule"
        ? "Ready to Schedule"
        : validation.scheduleInfo.utcIso
          ? "Ready (Dated Draft)"
          : "Ready (Draft)";
    pills.push(`<span class="queue-pill queue-pill-ok">${readyLabel}</span>`);
  }

  for (const w of validation.advisoryWarnings) {
    pills.push(`<span class="queue-pill queue-pill-warn" title="${escapeHtml(w)}">${escapeHtml(w)}</span>`);
  }

  const imgCount = item.inlineAttachments ? item.inlineAttachments.length : 0;
  if (imgCount > 0) {
    pills.push(
      `<span class="queue-pill queue-pill-info">${imgCount} inline image${imgCount === 1 ? "" : "s"}</span>`
    );
  }
  return pills.join("");
}

function updateOutlookQueueSummaryAndButtons() {
  const summaryEl = document.getElementById("outlookQueueSummary");
  const selectAllCb = document.getElementById("selectAllOutlookItems");
  const tzBadge = document.getElementById("outlookTimezoneBadge");
  const saveDirBtn = document.getElementById("saveQueueOneDriveBtn");
  const dlZipBtn = document.getElementById("downloadQueueZipBtn");
  const emlBtn = document.getElementById("downloadEmlZipBtn");

  if (tzBadge) {
    tzBadge.textContent = getLocalTimeZoneName();
  }

  const items = state.outlookQueue.items;
  const checkedItems = items.filter((it) => it.selected);
  const nowMs = Date.now();
  const invalidChecked = checkedItems.filter(
    (it) => !validateOutlookQueueItem(it, state.outlookQueue.mode, nowMs).isValid
  );
  const alreadySentCount = items.filter((it) => it.isAlreadySent).length;

  if (selectAllCb) {
    selectAllCb.checked = items.length > 0 && checkedItems.length === items.length;
    selectAllCb.indeterminate = checkedItems.length > 0 && checkedItems.length < items.length;
  }

  if (summaryEl) {
    if (state.outlookQueue.isBuilding) {
      summaryEl.textContent = "Preparing merged Outlook emails...";
    } else if (items.length === 0) {
      summaryEl.textContent = "Select at least one school and one template to build the Outlook queue.";
    } else {
      const parts = [
        `${checkedItems.length} of ${items.length} selected`,
        state.outlookQueue.mode === "schedule" ? "Auto-Schedule Send" : "Drafts Only",
      ];
      if (alreadySentCount > 0) {
        parts.push(`${alreadySentCount} already sent (unchecked)`);
      }
      if (invalidChecked.length > 0) {
        parts.push(`${invalidChecked.length} selected with blocking issue(s)`);
      }
      summaryEl.textContent = parts.join(" · ");
    }
  }

  const disableExport = state.outlookQueue.isBuilding || checkedItems.length === 0;
  if (saveDirBtn) {
    saveDirBtn.classList.toggle("hidden", typeof window.showDirectoryPicker !== "function");
    saveDirBtn.disabled = disableExport;
  }
  if (dlZipBtn) dlZipBtn.disabled = disableExport;
  if (emlBtn) emlBtn.disabled = disableExport;
}

function buildOutlookQueueRowHtml(item, validation) {
  const rowClasses = [
    item.selected && !validation.isValid ? "is-invalid-row" : "",
    item.isAlreadySent ? "is-sent-row" : "",
  ]
    .filter(Boolean)
    .join(" ");

  const shortTmpl = formatChecklistShortLabel(item.templateName).replace(/\.docx$/i, "");
  const dateColBadge = item.dateColUsed
    ? `<span class="mini-tag">${escapeHtml(item.dateColUsed)}</span>`
    : item.dateCol
      ? `<span class="mini-tag missing">${escapeHtml(item.dateCol)} (blank)</span>`
      : `<span class="mini-tag missing">Manual / Draft</span>`;

  return `
    <tr data-queue-id="${escapeHtml(item.id)}" class="${rowClasses}">
      <td class="col-check">
        <input type="checkbox" class="outlook-row-check" data-qid="${escapeHtml(item.id)}" ${item.selected ? "checked" : ""} aria-label="Include ${escapeHtml(item.schoolName)} ${escapeHtml(shortTmpl)}" />
      </td>
      <td>
        <div class="queue-school-cell">
          <strong>${escapeHtml(item.schoolName)}</strong>
          <span class="mini-meta">${escapeHtml(shortTmpl)}</span>
          <span class="queue-role-hint">${item.recipientRole === "volunteer" ? "Volunteer-facing" : "Comms / Secretary"}</span>
        </div>
      </td>
      <td>
        <div class="queue-inputs-stack">
          <label class="queue-inline-label">
            <span>To</span>
            <input type="text" class="queue-input outlook-field-input" data-qid="${escapeHtml(item.id)}" data-field="to" value="${escapeHtml(item.to)}" placeholder="recipient@school.edu" />
          </label>
          <label class="queue-inline-label">
            <span>CC</span>
            <input type="text" class="queue-input outlook-field-input" data-qid="${escapeHtml(item.id)}" data-field="cc" value="${escapeHtml(item.cc)}" placeholder="Optional CC" />
          </label>
        </div>
      </td>
      <td>
        <input type="text" class="queue-input outlook-field-input" data-qid="${escapeHtml(item.id)}" data-field="subject" value="${escapeHtml(item.subject)}" placeholder="Email subject" />
      </td>
      <td>
        <div class="queue-inputs-stack">
          <div class="queue-date-row">
            <input type="date" class="queue-input queue-date-input outlook-field-input" data-qid="${escapeHtml(item.id)}" data-field="sendDate" value="${escapeHtml(item.sendDate)}" />
            <input type="time" class="queue-input queue-time-input outlook-field-input" data-qid="${escapeHtml(item.id)}" data-field="sendTime" value="${escapeHtml(item.sendTime)}" />
          </div>
          <div>${dateColBadge}</div>
        </div>
      </td>
      <td class="outlook-status-cell">
        ${buildOutlookStatusPillsHtml(item, validation)}
      </td>
      <td>
        <button type="button" class="btn btn-ghost btn-sm open-outlook-preview-btn" data-qid="${escapeHtml(item.id)}">
          Preview
        </button>
      </td>
    </tr>
  `;
}

function renderOutlookQueueSection() {
  const emptyEl = document.getElementById("outlookQueueEmptyState");
  const wrapEl = document.getElementById("outlookQueueTableWrap");
  const tbody = document.getElementById("outlookQueueTableBody");
  if (!emptyEl || !wrapEl || !tbody) return;

  const items = state.outlookQueue.items;
  if (items.length === 0) {
    emptyEl.classList.remove("hidden");
    wrapEl.classList.add("hidden");
    tbody.innerHTML = "";
    const emptyMsgEl = emptyEl.querySelector("p");
    if (emptyMsgEl) {
      if (state.schools.length === 0) {
        emptyMsgEl.textContent =
          "Load your KHC spreadsheet, add at least one school above, and select templates to populate the Outlook email queue.";
      } else if (getSelectedSchoolIndices().length === 0) {
        emptyMsgEl.textContent =
          "Search and add at least one school in Select Schools above to populate the Outlook email queue.";
      } else {
        emptyMsgEl.textContent =
          "Select at least one template above to populate the Outlook email queue.";
      }
    }
    updateOutlookQueueSummaryAndButtons();
    return;
  }

  emptyEl.classList.add("hidden");
  wrapEl.classList.remove("hidden");
  const nowMs = Date.now();

  tbody.innerHTML = items
    .map((item) => {
      const validation = validateOutlookQueueItem(item, state.outlookQueue.mode, nowMs);
      return buildOutlookQueueRowHtml(item, validation);
    })
    .join("");

  updateOutlookQueueSummaryAndButtons();
}

function getSelectedValidatedQueuePayloads() {
  const checked = state.outlookQueue.items.filter((it) => it.selected);
  if (checked.length === 0) {
    showOutlookQueueStatus("warn", "Select at least one email row in the Outlook Queue first.");
    return null;
  }

  const nowMs = Date.now();
  const validated = checked.map((item) => ({
    item,
    validation: validateOutlookQueueItem(item, state.outlookQueue.mode, nowMs),
  }));
  const invalid = validated
    .filter(({ validation }) => !validation.isValid)
    .map(
      ({ item, validation }) =>
        `${item.schoolName} (${formatChecklistShortLabel(item.templateName)}): ${validation.blockingErrors.join(", ")}`
    );

  if (invalid.length > 0) {
    showOutlookQueueStatus(
      "err",
      `Fix ${invalid.length} selected row(s) before exporting: ${invalid.slice(0, 3).join(" | ")}${invalid.length > 3 ? " …" : ""}`
    );
    return null;
  }

  return validated;
}

function buildQueueSummaryCsv(entries, { fileExt = "json" } = {}) {
  const header = [
    "Queue File",
    "Mode",
    "School Name",
    "Template",
    "To",
    "CC",
    "Subject",
    "Send Local Time",
    "Send UTC (0x3FEF)",
    "Inline Images",
    "Already Sent Flag",
  ]
    .map(buildCsvCell)
    .join(",");

  const rows = entries.map(({ item, validation }) =>
    [
      `${item.slug}.${fileExt}`,
      state.outlookQueue.mode,
      item.schoolName,
      item.templateName,
      validation.toList.join("; "),
      validation.ccList.join("; "),
      item.subject,
      validation.scheduleInfo.localLabel || "",
      validation.scheduleInfo.utcIso || "",
      (item.inlineAttachments || []).length,
      item.sentLabel || "",
    ]
      .map(buildCsvCell)
      .join(",")
  );

  return [header, ...rows].join("\r\n");
}

async function saveOutlookQueueToOneDriveFolder() {
  if (typeof window.showDirectoryPicker !== "function") return;
  const entries = getSelectedValidatedQueuePayloads();
  if (!entries) return;

  try {
    const pickedDir = await window.showDirectoryPicker({ mode: "readwrite" });
    let queueDir = pickedDir;
    if (pickedDir.name.toLowerCase() !== "queue") {
      queueDir = await pickedDir.getDirectoryHandle("Queue", { create: true });
      for (const sub of ["Drafts-Pending", "Scheduled", "Processed", "Skipped", "Failed"]) {
        await pickedDir.getDirectoryHandle(sub, { create: true });
      }
    }

    let written = 0;
    for (const { item } of entries) {
      const payload = buildPowerAutomatePayloadForItem(item, state.outlookQueue.mode);
      await writeFileToDirectoryHandle(queueDir, `${item.slug}.json`, JSON.stringify(payload, null, 2));
      written++;
    }

    const folderLabel =
      pickedDir.name.toLowerCase() === "queue" ? pickedDir.name : `${pickedDir.name}/Queue`;
    showOutlookQueueStatus(
      "ok",
      `Saved ${written} Outlook queue file${written === 1 ? "" : "s"} to "${folderLabel}" (${state.outlookQueue.mode === "schedule" ? "Auto-Schedule mode" : "Draft-First mode"}).`
    );
  } catch (err) {
    if (err && err.name === "AbortError") return;
    console.error("Save to OneDrive folder failed:", err);
    showOutlookQueueStatus("err", `Could not write Outlook queue: ${err.message || err}`);
  }
}

async function downloadQueueZipArchive({
  buildFiles,
  zipFileName,
  successMessage,
  errorLabel,
}) {
  const entries = getSelectedValidatedQueuePayloads();
  if (!entries) return;

  try {
    const zip = new JSZip();
    buildFiles(zip, entries);

    const blob = await zip.generateAsync({
      type: "blob",
      compression: "DEFLATE",
      compressionOptions: { level: 6 },
    });
    triggerBlobDownload(blob, zipFileName);
    showOutlookQueueStatus("ok", successMessage(entries.length));
  } catch (err) {
    console.error(`${errorLabel} failed:`, err);
    showOutlookQueueStatus("err", `Could not ${errorLabel.toLowerCase()}: ${err.message || err}`);
  }
}

function downloadOutlookQueueZip() {
  return downloadQueueZipArchive({
    zipFileName: "KHC_Outlook_Queue.zip",
    errorLabel: "Package Outlook queue ZIP",
    buildFiles: (zip, entries) => {
      const queueFolder = zip.folder("Queue");
      for (const { item } of entries) {
        const payload = buildPowerAutomatePayloadForItem(item, state.outlookQueue.mode);
        queueFolder.file(`${item.slug}.json`, JSON.stringify(payload, null, 2));
      }
      zip.file("Schedule_Summary.csv", buildQueueSummaryCsv(entries, { fileExt: "json" }));
    },
    successMessage: (count) =>
      `Downloaded KHC_Outlook_Queue.zip (${count} email JSON file${count === 1 ? "" : "s"} + Schedule_Summary.csv).`,
  });
}

function exportOutlookEmlDraftsZip() {
  return downloadQueueZipArchive({
    zipFileName: "KHC_Outlook_EML_Drafts.zip",
    errorLabel: "Export .eml drafts",
    buildFiles: (zip, entries) => {
      for (const { item, validation } of entries) {
        const emlContent = buildEmlFromQueueItem({
          ...item,
          toList: validation.toList,
          ccList: validation.ccList,
        });
        zip.file(`${item.slug}.eml`, emlContent);
      }
      zip.file("Schedule_Manifest.csv", buildQueueSummaryCsv(entries, { fileExt: "eml" }));
    },
    successMessage: (count) =>
      `Exported ${count} .eml draft${count === 1 ? "" : "s"} + Schedule_Manifest.csv.`,
  });
}

function openOutlookEmailPreviewModal(itemId) {
  const item = state.outlookQueue.items.find((it) => it.id === itemId);
  const modal = document.getElementById("emailPreviewModal");
  if (!item || !modal) return;

  state.outlookQueue.previewItemId = itemId;
  const v = validateOutlookQueueItem(item, state.outlookQueue.mode);

  const titleEl = document.getElementById("emailPreviewModalTitle");
  const metaEl = document.getElementById("emailPreviewMeta");
  const hostEl = document.getElementById("emailPreviewBodyHost");

  if (titleEl) {
    titleEl.textContent = `${item.schoolName} — ${formatChecklistShortLabel(item.templateName)}`;
  }

  if (metaEl) {
    const scheduleText = v.scheduleInfo.utcIso
      ? `${v.scheduleInfo.localLabel} (UTC: ${v.scheduleInfo.utcIso})`
      : "No date set (Draft without scheduled delay-send)";
    const imgCount = item.inlineAttachments ? item.inlineAttachments.length : 0;
    metaEl.innerHTML = `
      <div><strong>To:</strong> ${escapeHtml(item.to || "—")}</div>
      ${item.cc ? `<div><strong>CC:</strong> ${escapeHtml(item.cc)}</div>` : ""}
      <div><strong>Subject:</strong> ${escapeHtml(item.subject || "—")}</div>
      <div><strong>Schedule:</strong> ${escapeHtml(scheduleText)} · <em>${state.outlookQueue.mode === "schedule" ? "Auto-Schedule Send" : "Draft-First"}</em></div>
      <div><strong>Inline Images:</strong> ${imgCount}</div>
    `;
  }

  if (hostEl) {
    const renderedHtml = buildPreviewHtmlWithInlineImages(item.htmlBody, item.previewDataUris);
    if (typeof hostEl.attachShadow === "function") {
      let shadow = hostEl.shadowRoot;
      if (!shadow) {
        shadow = hostEl.attachShadow({ mode: "open" });
      }
      shadow.innerHTML = `<style>:host{display:block;background:#ffffff;color:#1c1917;padding:20px;border-radius:8px;font-family:Calibri,Arial,Helvetica,sans-serif;font-size:11pt;line-height:1.5;}</style>${renderedHtml}`;
    } else {
      hostEl.innerHTML = renderedHtml;
    }
  }

  modal.classList.remove("hidden");
}

function closeOutlookEmailPreviewModal() {
  const modal = document.getElementById("emailPreviewModal");
  if (modal) modal.classList.add("hidden");
  state.outlookQueue.previewItemId = "";
}

function wireOutlookToolbarControls() {
  const modeGroup = document.getElementById("outlookModeGroup");
  const defaultTimeInput = document.getElementById("outlookDefaultTimeInput");
  const ccVolunteerCheck = document.getElementById("outlookCcVolunteerCheck");
  const refreshBtn = document.getElementById("refreshOutlookQueueBtn");
  const selectSecBtn = document.getElementById("outlookSelectSecTemplatesBtn");
  const selectAllTmplBtn = document.getElementById("outlookSelectAllTemplatesBtn");
  const chipsList = document.getElementById("outlookTemplateChipsList");
  const selectAllItems = document.getElementById("selectAllOutlookItems");
  const saveDirBtn = document.getElementById("saveQueueOneDriveBtn");
  const dlZipBtn = document.getElementById("downloadQueueZipBtn");
  const emlBtn = document.getElementById("downloadEmlZipBtn");

  if (modeGroup) {
    modeGroup.addEventListener("click", (e) => {
      const pill = e.target.closest(".format-pill[data-mode]");
      if (!pill) return;
      const mode = pill.getAttribute("data-mode");
      if (mode !== "draft" && mode !== "schedule") return;
      state.outlookQueue.mode = mode;
      modeGroup.querySelectorAll(".format-pill").forEach((btn) => {
        btn.classList.toggle("active", btn.getAttribute("data-mode") === mode);
      });
      clearOutlookQueueStatus();
      renderOutlookQueueSection();
    });
  }

  if (defaultTimeInput) {
    defaultTimeInput.addEventListener("change", (e) => {
      const nextTime = normalizeTimeHHMM(e.target.value, "08:00");
      state.outlookQueue.defaultSendTime = nextTime;
      for (const item of state.outlookQueue.items) {
        const ov = state.outlookQueue.userOverrides.get(item.id);
        if (!ov || ov.sendTime === undefined) {
          item.sendTime = nextTime;
        }
      }
      renderOutlookQueueSection();
    });
  }

  if (ccVolunteerCheck) {
    ccVolunteerCheck.addEventListener("change", (e) => {
      state.outlookQueue.ccVolunteer = Boolean(e.target.checked);
      for (const [key, ov] of state.outlookQueue.userOverrides.entries()) {
        if (ov && "cc" in ov) {
          delete ov.cc;
          if (Object.keys(ov).length === 0) state.outlookQueue.userOverrides.delete(key);
        }
      }
      rebuildOutlookQueue();
    });
  }

  if (refreshBtn) {
    refreshBtn.addEventListener("click", () => {
      clearOutlookQueueStatus();
      rebuildOutlookQueue({ resetOverrides: true });
    });
  }

  if (selectSecBtn) {
    selectSecBtn.addEventListener("click", () => {
      state.outlookQueue.selectedTemplateIds.clear();
      for (const tmpl of state.templates.values()) {
        if (tmpl.category === "secretary") {
          state.outlookQueue.selectedTemplateIds.add(tmpl.id);
        }
      }
      rebuildOutlookQueue();
    });
  }

  if (selectAllTmplBtn) {
    selectAllTmplBtn.addEventListener("click", () => {
      for (const tmpl of state.templates.values()) {
        state.outlookQueue.selectedTemplateIds.add(tmpl.id);
      }
      rebuildOutlookQueue();
    });
  }

  if (chipsList) {
    chipsList.addEventListener("change", (e) => {
      const cb = e.target.closest(".outlook-tmpl-filter-cb");
      if (!cb) return;
      const tid = cb.getAttribute("data-tid");
      if (!tid) return;
      if (cb.checked) state.outlookQueue.selectedTemplateIds.add(tid);
      else state.outlookQueue.selectedTemplateIds.delete(tid);
      rebuildOutlookQueue();
    });
  }

  if (selectAllItems) {
    selectAllItems.addEventListener("change", (e) => {
      const checked = Boolean(e.target.checked);
      for (const item of state.outlookQueue.items) {
        item.selected = checked;
        setQueueItemOverride(item.id, "selected", checked);
      }
      renderOutlookQueueSection();
    });
  }

  if (saveDirBtn) saveDirBtn.addEventListener("click", saveOutlookQueueToOneDriveFolder);
  if (dlZipBtn) dlZipBtn.addEventListener("click", downloadOutlookQueueZip);
  if (emlBtn) emlBtn.addEventListener("click", exportOutlookEmlDraftsZip);
}

function wireOutlookTableDelegation() {
  const queueBody = document.getElementById("outlookQueueTableBody");
  if (!queueBody) return;

  queueBody.addEventListener("change", (e) => {
    const rowCb = e.target.closest(".outlook-row-check");
    if (!rowCb) return;
    const qid = rowCb.getAttribute("data-qid");
    const item = state.outlookQueue.items.find((it) => it.id === qid);
    if (!item) return;
    item.selected = Boolean(rowCb.checked);
    setQueueItemOverride(qid, "selected", item.selected);
    updateOutlookRowValidationUi(item, rowCb.closest("tr"));
    updateOutlookQueueSummaryAndButtons();
  });

  queueBody.addEventListener("input", (e) => {
    const inp = e.target.closest(".outlook-field-input");
    if (!inp) return;
    const qid = inp.getAttribute("data-qid");
    const field = inp.getAttribute("data-field");
    const item = state.outlookQueue.items.find((it) => it.id === qid);
    if (!item || !field) return;

    item[field] = inp.value;
    setQueueItemOverride(qid, field, inp.value);
    updateOutlookRowValidationUi(item, inp.closest("tr"));
    updateOutlookQueueSummaryAndButtons();
  });

  queueBody.addEventListener("click", (e) => {
    const btn = e.target.closest(".open-outlook-preview-btn");
    if (!btn) return;
    openOutlookEmailPreviewModal(btn.getAttribute("data-qid"));
  });
}

function wireOutlookPreviewModal() {
  const modal = document.getElementById("emailPreviewModal");
  const closeModalBtn = document.getElementById("closeEmailPreviewModalBtn");

  if (closeModalBtn) closeModalBtn.addEventListener("click", closeOutlookEmailPreviewModal);
  if (modal) {
    modal.addEventListener("click", (e) => {
      if (e.target === modal) closeOutlookEmailPreviewModal();
    });
  }
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && state.outlookQueue.previewItemId) {
      closeOutlookEmailPreviewModal();
    }
  });
}

function wireOutlookQueueEvents() {
  wireOutlookToolbarControls();
  wireOutlookTableDelegation();
  wireOutlookPreviewModal();
  renderOutlookQueueSection();
}
