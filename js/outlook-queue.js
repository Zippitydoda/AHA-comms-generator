/* KHC Communication Merge Studio — Step 4B: Outlook Draft & Delay-Send Queue UI & Export */

function makeQueueOverrideKey(schoolIndex, templateId) {
  return `${schoolIndex}::${templateId}`;
}

function getEffectiveOutlookTemplates() {
  return getOrderedTemplates({ includeDisabledGroups: true }).filter((templateRecord) =>
    state.outlookQueue.selectedTemplateIds.has(templateRecord.id)
  );
}

function syncOutlookTemplateSelectionDefaults() {
  const allTemplates = getOrderedTemplates({ includeDisabledGroups: true });
  const existingIds = new Set(allTemplates.map((templateRecord) => templateRecord.id));

  for (const templateId of Array.from(state.outlookQueue.selectedTemplateIds)) {
    if (!existingIds.has(templateId)) {
      state.outlookQueue.selectedTemplateIds.delete(templateId);
      state.outlookQueue.initializedTemplateIds.delete(templateId);
    }
  }

  // Auto-check Secretary Email templates on first discovery; leave user toggles intact afterward
  for (const templateRecord of allTemplates) {
    if (!state.outlookQueue.initializedTemplateIds.has(templateRecord.id)) {
      state.outlookQueue.initializedTemplateIds.add(templateRecord.id);
      if (templateRecord.category === "secretary") {
        state.outlookQueue.selectedTemplateIds.add(templateRecord.id);
      }
    }
  }
}

function renderOutlookTemplateFilterChips() {
  const chipsWrapper = document.getElementById("outlookTemplateChipsWrap");
  const chipsListElement = document.getElementById("outlookTemplateChipsList");
  if (!chipsWrapper || !chipsListElement) return;

  const allTemplates = getOrderedTemplates({ includeDisabledGroups: true });
  if (allTemplates.length === 0) {
    chipsWrapper.classList.add("hidden");
    chipsListElement.innerHTML = "";
    return;
  }

  chipsWrapper.classList.remove("hidden");
  chipsListElement.innerHTML = allTemplates
    .map((templateRecord) => {
      const checked = state.outlookQueue.selectedTemplateIds.has(templateRecord.id);
      const shortName = formatChecklistShortLabel(templateRecord.name).replace(/\.docx$/i, "");
      const categoryLabel =
        templateRecord.category === "secretary"
          ? "Sec"
          : templateRecord.category === "school"
            ? "Pkg"
            : "Extra";
      return `
        <label class="outlook-chip ${checked ? "is-checked" : ""}" title="${escapeHtml(templateRecord.name)}">
          <input type="checkbox" class="outlook-tmpl-filter-cb" data-tid="${escapeHtml(templateRecord.id)}" ${checked ? "checked" : ""} />
          <span class="chip-cat chip-cat-${escapeHtml(templateRecord.category)}">${categoryLabel}</span>
          <span>${escapeHtml(shortName)}</span>
        </label>
      `;
    })
    .join("");
}

function buildCsvCell(cellValue) {
  let sanitizedValue = String(cellValue == null ? "" : cellValue).replace(/\r?\n/g, " ");
  // Guard CSV formula injection when opened in Excel
  if (/^[=+\-@\t\r]/.test(sanitizedValue)) {
    sanitizedValue = `'${sanitizedValue}`;
  }
  return `"${sanitizedValue.replace(/"/g, '""')}"`;
}

function buildQueueSlug(item) {
  const datePart = item.sendDate ? sanitizeFilename(item.sendDate) : "undated";
  const schoolSlug = sanitizeFilename(item.schoolName || "school")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 36) || "school";
  const templateSlug = sanitizeFilename((item.templateName || "email").replace(/\.docx$/i, ""))
    .toLowerCase()
    .replace(/template|school|fy\d{2}/gi, "")
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 36) || "email";
  return `${datePart}_${schoolSlug}_${templateSlug}`;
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
    inlineAttachments: (item.inlineAttachments || []).map((attachment) => ({ ...attachment })),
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
    const toLower = new Set(toList.map((address) => address.toLowerCase()));
    for (const volunteerAddress of volunteerEmails) {
      if (!toLower.has(volunteerAddress.toLowerCase())) {
        ccList.push(volunteerAddress);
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
  const columnByNormalizedKey = new Map();
  for (const key of Object.keys(row)) {
    if (!key || key.startsWith("_")) continue;
    const normalizedKey = normalizeMergeKey(key);
    if (normalizedKey && !columnByNormalizedKey.has(normalizedKey)) {
      columnByNormalizedKey.set(normalizedKey, key);
    }
  }
  for (const candidate of headerCandidates) {
    if (!candidate) continue;
    if (candidate in row) {
      return { col: candidate, value: row[candidate] };
    }
    const matchedKey = columnByNormalizedKey.get(normalizeMergeKey(candidate));
    if (matchedKey) {
      return { col: matchedKey, value: row[matchedKey] };
    }
  }
  return { col: null, value: null };
}

function inferEmailMetaForTemplate(templateRecord, row = null) {
  const fileName = templateRecord ? templateRecord.name : "";
  const rule = resolveTemplateRule(fileName);
  const dateCol = rule.dateCol || (templateRecord && templateRecord.dateCol) || null;
  const fallbackDateCol = rule.fallbackDateCol || null;
  let recipientRole = rule.role || "comms";

  if (
    Array.isArray(templateRecord && templateRecord.placeholders) &&
    templateRecord.placeholders.length > 0
  ) {
    const normalizedPlaceholders = templateRecord.placeholders.map((placeholderToken) =>
      normalizeMergeKey(placeholderToken)
    );
    if (
      normalizedPlaceholders.includes("volunteername") &&
      !normalizedPlaceholders.includes("commsname")
    ) {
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
      const fallbackLookup = lookupRowValueByHeaders(row, [fallbackDateCol]);
      const fallbackIsoDate = toIsoDateInputValue(fallbackLookup.value);
      if (fallbackIsoDate) {
        isoDate = fallbackIsoDate;
        dateColUsed = fallbackLookup.col || fallbackDateCol;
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
      const sentValueText = cleanStr(found.value);
      if (sentValueText && !NEGATIVE_SENT_VALUES.has(sentValueText.toLowerCase())) {
        isAlreadySent = true;
        sentColMatched = found.col || candidate;
        sentLabel = `${sentColMatched}: ${sentValueText}`;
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
  const overrideRecord = state.outlookQueue.userOverrides.get(itemId) || {};
  overrideRecord[field] = value;
  state.outlookQueue.userOverrides.set(itemId, overrideRecord);
}

async function buildQueueItemForSchoolTemplate({
  row,
  schoolIndex,
  mergeInfo,
  templateRecord,
  usedSlugs,
  buildSequence,
}) {
  const cache = await getOrCreateTemplateCache(templateRecord);
  if (buildSequence !== state.outlookQueue.buildSeq) return null;

  const docxBytes = await generateMergedDocx(templateRecord.buf, mergeInfo, {
    previewFast: true,
    cachedTemplate: cache,
  });
  const emailDoc = await convertMergedDocxToEmail(docxBytes, {
    schoolName: mergeInfo.schoolName,
    templateName: templateRecord.name,
  });
  if (buildSequence !== state.outlookQueue.buildSeq) return null;

  const emailMetadata = inferEmailMetaForTemplate(templateRecord, row);
  const defaultRecipients = resolveDefaultRecipientsForRow(
    row,
    emailMetadata.recipientRole,
    state.outlookQueue.ccVolunteer
  );
  const key = makeQueueOverrideKey(schoolIndex, templateRecord.id);
  const overrideRecord = state.outlookQueue.userOverrides.get(key) || {};

  const item = {
    id: key,
    schoolIdx: schoolIndex,
    templateId: templateRecord.id,
    schoolName: mergeInfo.schoolName,
    templateName: templateRecord.name,
    category: templateRecord.category,
    recipientRole: emailMetadata.recipientRole,
    dateCol: emailMetadata.dateCol,
    dateColUsed: emailMetadata.dateColUsed,
    isAlreadySent: emailMetadata.isAlreadySent,
    sentLabel: emailMetadata.sentLabel,
    selected:
      overrideRecord.selected !== undefined
        ? Boolean(overrideRecord.selected)
        : !emailMetadata.isAlreadySent,
    to: overrideRecord.to !== undefined ? overrideRecord.to : defaultRecipients.to,
    cc: overrideRecord.cc !== undefined ? overrideRecord.cc : defaultRecipients.cc,
    subject: overrideRecord.subject !== undefined ? overrideRecord.subject : emailDoc.subject,
    sendDate:
      overrideRecord.sendDate !== undefined ? overrideRecord.sendDate : emailMetadata.isoDate,
    sendTime:
      overrideRecord.sendTime !== undefined
        ? overrideRecord.sendTime
        : state.outlookQueue.defaultSendTime,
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
    (slugKey) => slugKey
  );
  return item;
}

async function rebuildOutlookQueue({ resetOverrides = false } = {}) {
  syncOutlookTemplateSelectionDefaults();
  renderOutlookTemplateFilterChips();

  if (resetOverrides) {
    state.outlookQueue.userOverrides.clear();
  }

  const buildSequence = ++state.outlookQueue.buildSeq;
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

      for (const templateRecord of selectedTemplates) {
        if (buildSequence !== state.outlookQueue.buildSeq) return state.outlookQueue.items;
        const item = await buildQueueItemForSchoolTemplate({
          row,
          schoolIndex: schoolIdx,
          mergeInfo,
          templateRecord,
          usedSlugs,
          buildSequence,
        });
        if (!item) return state.outlookQueue.items;
        nextItems.push(item);
      }
    }

    if (buildSequence !== state.outlookQueue.buildSeq) return state.outlookQueue.items;
    state.outlookQueue.items = nextItems;
    state.outlookQueue.isBuilding = false;
    renderOutlookQueueSection();
    return nextItems;
  } catch (err) {
    if (buildSequence !== state.outlookQueue.buildSeq) return state.outlookQueue.items;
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

function updateOutlookRowValidationUi(item, tableRowElement) {
  if (!tableRowElement) return;
  const validation = validateOutlookQueueItem(item, state.outlookQueue.mode);
  const pillCell = tableRowElement.querySelector(".outlook-status-cell");
  if (pillCell) {
    pillCell.innerHTML = buildOutlookStatusPillsHtml(item, validation);
  }
  tableRowElement.classList.toggle("is-invalid-row", item.selected && !validation.isValid);
  tableRowElement.classList.toggle("is-sent-row", item.isAlreadySent);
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

  for (const warningMessage of validation.advisoryWarnings) {
    pills.push(
      `<span class="queue-pill queue-pill-warn" title="${escapeHtml(warningMessage)}">${escapeHtml(warningMessage)}</span>`
    );
  }

  const inlineImageCount = item.inlineAttachments ? item.inlineAttachments.length : 0;
  if (inlineImageCount > 0) {
    pills.push(
      `<span class="queue-pill queue-pill-info">${inlineImageCount} inline image${inlineImageCount === 1 ? "" : "s"}</span>`
    );
  }
  return pills.join("");
}

function updateOutlookQueueSummaryAndButtons() {
  const summaryElement = document.getElementById("outlookQueueSummary");
  const selectAllCheckbox = document.getElementById("selectAllOutlookItems");
  const timeZoneBadge = document.getElementById("outlookTimezoneBadge");
  const saveToFolderButton = document.getElementById("saveQueueOneDriveBtn");
  const downloadZipButton = document.getElementById("downloadQueueZipBtn");
  const downloadEmlButton = document.getElementById("downloadEmlZipBtn");

  if (timeZoneBadge) {
    timeZoneBadge.textContent = getLocalTimeZoneName();
  }

  const items = state.outlookQueue.items;
  const checkedItems = items.filter((queueItem) => queueItem.selected);
  const nowMs = Date.now();
  const invalidChecked = checkedItems.filter(
    (queueItem) => !validateOutlookQueueItem(queueItem, state.outlookQueue.mode, nowMs).isValid
  );
  const alreadySentCount = items.filter((queueItem) => queueItem.isAlreadySent).length;

  if (selectAllCheckbox) {
    selectAllCheckbox.checked = items.length > 0 && checkedItems.length === items.length;
    selectAllCheckbox.indeterminate =
      checkedItems.length > 0 && checkedItems.length < items.length;
  }

  if (summaryElement) {
    if (state.outlookQueue.isBuilding) {
      summaryElement.textContent = "Preparing merged Outlook emails...";
    } else if (items.length === 0) {
      summaryElement.textContent =
        "Select at least one school and one template to build the Outlook queue.";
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
      summaryElement.textContent = parts.join(" · ");
    }
  }

  const disableExport = state.outlookQueue.isBuilding || checkedItems.length === 0;
  if (saveToFolderButton) {
    saveToFolderButton.classList.toggle("hidden", typeof window.showDirectoryPicker !== "function");
    saveToFolderButton.disabled = disableExport;
  }
  if (downloadZipButton) downloadZipButton.disabled = disableExport;
  if (downloadEmlButton) downloadEmlButton.disabled = disableExport;
}

function buildOutlookQueueRowHtml(item, validation) {
  const rowClasses = [
    item.selected && !validation.isValid ? "is-invalid-row" : "",
    item.isAlreadySent ? "is-sent-row" : "",
  ]
    .filter(Boolean)
    .join(" ");

  const shortTemplateName = formatChecklistShortLabel(item.templateName).replace(/\.docx$/i, "");
  const dateColumnBadgeHtml = item.dateColUsed
    ? `<span class="mini-tag">${escapeHtml(item.dateColUsed)}</span>`
    : item.dateCol
      ? `<span class="mini-tag missing">${escapeHtml(item.dateCol)} (blank)</span>`
      : `<span class="mini-tag missing">Manual / Draft</span>`;

  return `
    <tr data-queue-id="${escapeHtml(item.id)}" class="${rowClasses}">
      <td class="col-check">
        <input type="checkbox" class="outlook-row-check" data-qid="${escapeHtml(item.id)}" ${item.selected ? "checked" : ""} aria-label="Include ${escapeHtml(item.schoolName)} ${escapeHtml(shortTemplateName)}" />
      </td>
      <td>
        <div class="queue-school-cell">
          <strong>${escapeHtml(item.schoolName)}</strong>
          <span class="mini-meta">${escapeHtml(shortTemplateName)}</span>
          <span class="queue-role-hint">${item.recipientRole === "volunteer" ? "Volunteer-facing" : "Comms / Secretary"}</span>
        </div>
      </td>
      <td>
        <div class="queue-inputs-stack">
          <label class="queue-inline-label">
            <span>To</span>
            <input type="text" class="queue-input outlook-field-input" data-qid="${escapeHtml(item.id)}" data-field="to" value="${escapeHtml(item.to)}" placeholder="recipient@school.edu" aria-label="To recipients for ${escapeHtml(item.schoolName)} ${escapeHtml(shortTemplateName)}" />
          </label>
          <label class="queue-inline-label">
            <span>CC</span>
            <input type="text" class="queue-input outlook-field-input" data-qid="${escapeHtml(item.id)}" data-field="cc" value="${escapeHtml(item.cc)}" placeholder="Optional CC" aria-label="CC recipients for ${escapeHtml(item.schoolName)} ${escapeHtml(shortTemplateName)}" />
          </label>
        </div>
      </td>
      <td>
        <input type="text" class="queue-input outlook-field-input" data-qid="${escapeHtml(item.id)}" data-field="subject" value="${escapeHtml(item.subject)}" placeholder="Email subject" aria-label="Subject for ${escapeHtml(item.schoolName)} ${escapeHtml(shortTemplateName)}" />
      </td>
      <td>
        <div class="queue-inputs-stack">
          <div class="queue-date-row">
            <input type="date" class="queue-input queue-date-input outlook-field-input" data-qid="${escapeHtml(item.id)}" data-field="sendDate" value="${escapeHtml(item.sendDate)}" aria-label="Send date for ${escapeHtml(item.schoolName)} ${escapeHtml(shortTemplateName)}" />
            <input type="time" class="queue-input queue-time-input outlook-field-input" data-qid="${escapeHtml(item.id)}" data-field="sendTime" value="${escapeHtml(item.sendTime)}" aria-label="Send time for ${escapeHtml(item.schoolName)} ${escapeHtml(shortTemplateName)}" />
          </div>
          <div>${dateColumnBadgeHtml}</div>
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
  const emptyStateElement = document.getElementById("outlookQueueEmptyState");
  const tableWrapperElement = document.getElementById("outlookQueueTableWrap");
  const tableBodyElement = document.getElementById("outlookQueueTableBody");
  if (!emptyStateElement || !tableWrapperElement || !tableBodyElement) return;

  const items = state.outlookQueue.items;
  if (items.length === 0) {
    emptyStateElement.classList.remove("hidden");
    tableWrapperElement.classList.add("hidden");
    tableBodyElement.innerHTML = "";
    const emptyMessageElement = emptyStateElement.querySelector("p");
    if (emptyMessageElement) {
      if (state.schools.length === 0) {
        emptyMessageElement.textContent =
          "Load your KHC spreadsheet, add at least one school above, and select templates to populate the Outlook email queue.";
      } else if (getSelectedSchoolIndices().length === 0) {
        emptyMessageElement.textContent =
          "Search and add at least one school in Select Schools above to populate the Outlook email queue.";
      } else {
        emptyMessageElement.textContent =
          "Select at least one template above to populate the Outlook email queue.";
      }
    }
    updateOutlookQueueSummaryAndButtons();
    return;
  }

  emptyStateElement.classList.add("hidden");
  tableWrapperElement.classList.remove("hidden");
  const nowMs = Date.now();

  tableBodyElement.innerHTML = items
    .map((item) => {
      const validation = validateOutlookQueueItem(item, state.outlookQueue.mode, nowMs);
      return buildOutlookQueueRowHtml(item, validation);
    })
    .join("");

  updateOutlookQueueSummaryAndButtons();
}

function getSelectedValidatedQueuePayloads() {
  const checked = state.outlookQueue.items.filter((queueItem) => queueItem.selected);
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
    const selectedDirectoryHandle = await window.showDirectoryPicker({ mode: "readwrite" });
    let queueDirectoryHandle = selectedDirectoryHandle;
    if (selectedDirectoryHandle.name.toLowerCase() !== "queue") {
      queueDirectoryHandle = await selectedDirectoryHandle.getDirectoryHandle("Queue", {
        create: true,
      });
      for (const subfolderName of [
        "Drafts-Pending",
        "Scheduled",
        "Processed",
        "Skipped",
        "Failed",
      ]) {
        await selectedDirectoryHandle.getDirectoryHandle(subfolderName, { create: true });
      }
    }

    let written = 0;
    for (const { item } of entries) {
      const payload = buildPowerAutomatePayloadForItem(item, state.outlookQueue.mode);
      await writeFileToDirectoryHandle(
        queueDirectoryHandle,
        `${item.slug}.json`,
        JSON.stringify(payload, null, 2)
      );
      written++;
    }

    const folderLabel =
      selectedDirectoryHandle.name.toLowerCase() === "queue"
        ? selectedDirectoryHandle.name
        : `${selectedDirectoryHandle.name}/Queue`;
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

let lastEmailPreviewTriggerElement = null;

function openOutlookEmailPreviewModal(itemId) {
  const item = state.outlookQueue.items.find((queueItem) => queueItem.id === itemId);
  const modal = document.getElementById("emailPreviewModal");
  if (!item || !modal) return;

  lastEmailPreviewTriggerElement = document.activeElement instanceof HTMLElement ? document.activeElement : null;
  state.outlookQueue.previewItemId = itemId;
  const validation = validateOutlookQueueItem(item, state.outlookQueue.mode);

  const modalTitleElement = document.getElementById("emailPreviewModalTitle");
  const modalMetadataElement = document.getElementById("emailPreviewMeta");
  const previewBodyHostElement = document.getElementById("emailPreviewBodyHost");

  if (modalTitleElement) {
    modalTitleElement.textContent = `${item.schoolName} — ${formatChecklistShortLabel(item.templateName)}`;
  }

  if (modalMetadataElement) {
    const scheduleText = validation.scheduleInfo.utcIso
      ? `${validation.scheduleInfo.localLabel} (UTC: ${validation.scheduleInfo.utcIso})`
      : "No date set (Draft without scheduled delay-send)";
    const inlineImageCount = item.inlineAttachments ? item.inlineAttachments.length : 0;
    modalMetadataElement.innerHTML = `
      <div><strong>To:</strong> ${escapeHtml(item.to || "—")}</div>
      ${item.cc ? `<div><strong>CC:</strong> ${escapeHtml(item.cc)}</div>` : ""}
      <div><strong>Subject:</strong> ${escapeHtml(item.subject || "—")}</div>
      <div><strong>Schedule:</strong> ${escapeHtml(scheduleText)} · <em>${state.outlookQueue.mode === "schedule" ? "Auto-Schedule Send" : "Draft-First"}</em></div>
      <div><strong>Inline Images:</strong> ${inlineImageCount}</div>
    `;
  }

  if (previewBodyHostElement) {
    const renderedHtml = buildPreviewHtmlWithInlineImages(item.htmlBody, item.previewDataUris);
    if (typeof previewBodyHostElement.attachShadow === "function") {
      let shadow = previewBodyHostElement.shadowRoot;
      if (!shadow) {
        shadow = previewBodyHostElement.attachShadow({ mode: "open" });
      }
      shadow.innerHTML = `<style>:host{display:block;background:#ffffff;color:#1c1917;padding:20px;border-radius:8px;font-family:Calibri,Arial,Helvetica,sans-serif;font-size:11pt;line-height:1.5;}</style>${renderedHtml}`;
    } else {
      previewBodyHostElement.innerHTML = renderedHtml;
    }
  }

  modal.classList.remove("hidden");
  const closeModalButton = document.getElementById("closeEmailPreviewModalBtn");
  if (closeModalButton) closeModalButton.focus();
}

function closeOutlookEmailPreviewModal() {
  const modal = document.getElementById("emailPreviewModal");
  if (modal) modal.classList.add("hidden");
  state.outlookQueue.previewItemId = "";
  if (lastEmailPreviewTriggerElement && typeof lastEmailPreviewTriggerElement.focus === "function") {
    lastEmailPreviewTriggerElement.focus();
  }
  lastEmailPreviewTriggerElement = null;
}

function wireOutlookToolbarControls() {
  const modeGroup = document.getElementById("outlookModeGroup");
  const defaultTimeInput = document.getElementById("outlookDefaultTimeInput");
  const ccVolunteerCheck = document.getElementById("outlookCcVolunteerCheck");
  const refreshButton = document.getElementById("refreshOutlookQueueBtn");
  const selectSecretaryButton = document.getElementById("outlookSelectSecTemplatesBtn");
  const selectAllTemplatesButton = document.getElementById("outlookSelectAllTemplatesBtn");
  const chipsList = document.getElementById("outlookTemplateChipsList");
  const selectAllItems = document.getElementById("selectAllOutlookItems");
  const saveToFolderButton = document.getElementById("saveQueueOneDriveBtn");
  const downloadZipButton = document.getElementById("downloadQueueZipBtn");
  const downloadEmlButton = document.getElementById("downloadEmlZipBtn");

  if (modeGroup) {
    modeGroup.addEventListener("click", (e) => {
      const pill = e.target.closest(".format-pill[data-mode]");
      if (!pill) return;
      const mode = pill.getAttribute("data-mode");
      if (mode !== "draft" && mode !== "schedule") return;
      state.outlookQueue.mode = mode;
      modeGroup.querySelectorAll(".format-pill").forEach((pillButton) => {
        const isSelected = pillButton.getAttribute("data-mode") === mode;
        pillButton.classList.toggle("active", isSelected);
        pillButton.setAttribute("aria-pressed", String(isSelected));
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
        const overrideRecord = state.outlookQueue.userOverrides.get(item.id);
        if (!overrideRecord || overrideRecord.sendTime === undefined) {
          item.sendTime = nextTime;
        }
      }
      renderOutlookQueueSection();
    });
  }

  if (ccVolunteerCheck) {
    ccVolunteerCheck.addEventListener("change", (e) => {
      state.outlookQueue.ccVolunteer = Boolean(e.target.checked);
      for (const [key, overrideRecord] of state.outlookQueue.userOverrides.entries()) {
        if (overrideRecord && "cc" in overrideRecord) {
          delete overrideRecord.cc;
          if (Object.keys(overrideRecord).length === 0) {
            state.outlookQueue.userOverrides.delete(key);
          }
        }
      }
      rebuildOutlookQueue();
    });
  }

  if (refreshButton) {
    refreshButton.addEventListener("click", () => {
      clearOutlookQueueStatus();
      rebuildOutlookQueue({ resetOverrides: true });
    });
  }

  if (selectSecretaryButton) {
    selectSecretaryButton.addEventListener("click", () => {
      state.outlookQueue.selectedTemplateIds.clear();
      for (const templateRecord of state.templates.values()) {
        if (templateRecord.category === "secretary") {
          state.outlookQueue.selectedTemplateIds.add(templateRecord.id);
        }
      }
      rebuildOutlookQueue();
    });
  }

  if (selectAllTemplatesButton) {
    selectAllTemplatesButton.addEventListener("click", () => {
      for (const templateRecord of state.templates.values()) {
        state.outlookQueue.selectedTemplateIds.add(templateRecord.id);
      }
      rebuildOutlookQueue();
    });
  }

  if (chipsList) {
    chipsList.addEventListener("change", (e) => {
      const checkboxElement = e.target.closest(".outlook-tmpl-filter-cb");
      if (!checkboxElement) return;
      const templateId = checkboxElement.getAttribute("data-tid");
      if (!templateId) return;
      if (checkboxElement.checked) state.outlookQueue.selectedTemplateIds.add(templateId);
      else state.outlookQueue.selectedTemplateIds.delete(templateId);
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

  if (saveToFolderButton) {
    saveToFolderButton.addEventListener("click", saveOutlookQueueToOneDriveFolder);
  }
  if (downloadZipButton) downloadZipButton.addEventListener("click", downloadOutlookQueueZip);
  if (downloadEmlButton) downloadEmlButton.addEventListener("click", exportOutlookEmlDraftsZip);
}

function wireOutlookTableDelegation() {
  const queueBody = document.getElementById("outlookQueueTableBody");
  if (!queueBody) return;

  queueBody.addEventListener("change", (e) => {
    const rowCheckbox = e.target.closest(".outlook-row-check");
    if (!rowCheckbox) return;
    const queueItemId = rowCheckbox.getAttribute("data-qid");
    const item = state.outlookQueue.items.find((queueItem) => queueItem.id === queueItemId);
    if (!item) return;
    item.selected = Boolean(rowCheckbox.checked);
    setQueueItemOverride(queueItemId, "selected", item.selected);
    updateOutlookRowValidationUi(item, rowCheckbox.closest("tr"));
    updateOutlookQueueSummaryAndButtons();
  });

  queueBody.addEventListener("input", (e) => {
    const fieldInput = e.target.closest(".outlook-field-input");
    if (!fieldInput) return;
    const queueItemId = fieldInput.getAttribute("data-qid");
    const field = fieldInput.getAttribute("data-field");
    const item = state.outlookQueue.items.find((queueItem) => queueItem.id === queueItemId);
    if (!item || !field) return;

    item[field] = fieldInput.value;
    setQueueItemOverride(queueItemId, field, fieldInput.value);
    updateOutlookRowValidationUi(item, fieldInput.closest("tr"));
    updateOutlookQueueSummaryAndButtons();
  });

  queueBody.addEventListener("click", (e) => {
    const previewButton = e.target.closest(".open-outlook-preview-btn");
    if (!previewButton) return;
    openOutlookEmailPreviewModal(previewButton.getAttribute("data-qid"));
  });
}

function wireOutlookPreviewModal() {
  const modal = document.getElementById("emailPreviewModal");
  const closeModalButton = document.getElementById("closeEmailPreviewModalBtn");

  if (closeModalButton) closeModalButton.addEventListener("click", closeOutlookEmailPreviewModal);
  if (modal) {
    modal.addEventListener("click", (e) => {
      if (e.target === modal) closeOutlookEmailPreviewModal();
    });
  }
  document.addEventListener("keydown", (e) => {
    if (!state.outlookQueue.previewItemId || !modal || modal.classList.contains("hidden")) return;
    if (e.key === "Escape") {
      e.preventDefault();
      closeOutlookEmailPreviewModal();
      return;
    }
    if (e.key === "Tab") {
      const focusable = Array.from(
        modal.querySelectorAll('button:not([disabled]), [href], input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])')
      ).filter((el) => el.offsetParent !== null);
      if (focusable.length === 0) return;
      const first = focusable[0];
      const last = focusable[focusable.length - 1];
      if (e.shiftKey && document.activeElement === first) {
        e.preventDefault();
        last.focus();
      } else if (!e.shiftKey && document.activeElement === last) {
        e.preventDefault();
        first.focus();
      }
    }
  });
}

function wireOutlookQueueEvents() {
  wireOutlookToolbarControls();
  wireOutlookTableDelegation();
  wireOutlookPreviewModal();
  renderOutlookQueueSection();
}
