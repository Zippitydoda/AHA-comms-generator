/* KHC Communication Merge Studio — UI Rendering, Live Preview Studio & Inline Editor */

function formatChecklistShortLabel(fileName) {
  return fileName
    .replace(/^(\d+)\s+TEMPLATE\s*-\s*/i, "$1. ")
    .replace(/^TEMPLATE\s*-\s*/i, "")
    .replace(/^SCHOOL\s*-\s*/i, "");
}

function renderSingleTemplateGroupChecklist({
  listEl,
  badgeEl,
  wrapEl,
  expectedDefs,
  category,
}) {
  const loadedInCat = Array.from(state.templates.values()).filter((t) => t.category === category);
  const { slots, unmatchedLoaded } = matchTemplatesAgainstExpected(loadedInCat, expectedDefs);
  const htmlItems = [];
  let matchedCount = 0;

  for (const { expected: exp, matched: found } of slots) {
    if (found) matchedCount++;

    const displaySource = found ? found.name : exp.name;
    const shortLabel = formatChecklistShortLabel(displaySource);
    const activePreview = found && state.preview.templateId === found.id;

    htmlItems.push(`
      <li class="template-item ${found ? "loaded clickable" : ""} ${activePreview ? "active-preview" : ""}"
          ${found ? `data-template-id="${escapeHtml(found.id)}" role="button" tabindex="0"` : ""}
          title="${escapeHtml(found ? `Click to preview ${found.name}` : exp.name)}">
        <span class="check-dot">${found ? "✓" : "•"}</span>
        <span class="t-name">${escapeHtml(shortLabel)}</span>
      </li>
    `);
  }

  // Additional templates within this same category
  for (const extraInCat of unmatchedLoaded) {
    const activePreview = state.preview.templateId === extraInCat.id;
    htmlItems.push(`
      <li class="template-item loaded extra clickable ${activePreview ? "active-preview" : ""}"
          data-template-id="${escapeHtml(extraInCat.id)}"
          role="button"
          tabindex="0"
          title="Click to preview ${escapeHtml(extraInCat.name)}">
        <span class="check-dot">+</span>
        <span class="t-name">${escapeHtml(formatChecklistShortLabel(extraInCat.name))}</span>
      </li>
    `);
  }

  listEl.innerHTML = htmlItems.join("");
  badgeEl.textContent = `${matchedCount} / ${expectedDefs.length} ready`;
  badgeEl.classList.toggle("all-ready", matchedCount === expectedDefs.length);
  wrapEl.classList.toggle("group-disabled", !state.groupToggles[category]);
}

function renderTemplateChecklists() {
  renderSingleTemplateGroupChecklist({
    listEl: document.getElementById("templateChecklist"),
    badgeEl: document.getElementById("templateCountBadge"),
    wrapEl: document.getElementById("schoolTemplatesGroupWrap"),
    expectedDefs: EXPECTED_SCHOOL_TEMPLATES,
    category: "school",
  });

  renderSingleTemplateGroupChecklist({
    listEl: document.getElementById("secretaryChecklist"),
    badgeEl: document.getElementById("secretaryCountBadge"),
    wrapEl: document.getElementById("secretaryTemplatesGroupWrap"),
    expectedDefs: EXPECTED_SECRETARY_TEMPLATES,
    category: "secretary",
  });

  // Extra custom templates
  const extraWrap = document.getElementById("extraTemplatesGroupWrap");
  const extraList = document.getElementById("extraChecklist");
  const extraBadge = document.getElementById("extraCountBadge");
  const extras = Array.from(state.templates.values()).filter((t) => t.category === "extra");

  if (extras.length > 0) {
    extraWrap.classList.remove("hidden");
    extraWrap.classList.toggle("group-disabled", !state.groupToggles.extra);
    extraBadge.textContent = `${extras.length} loaded`;
    extraBadge.classList.add("all-ready");
    extraList.innerHTML = extras
      .map((item) => {
        const activePreview = state.preview.templateId === item.id;
        return `
          <li class="template-item loaded extra clickable ${activePreview ? "active-preview" : ""}"
              data-template-id="${escapeHtml(item.id)}"
              role="button"
              tabindex="0"
              title="Click to preview ${escapeHtml(item.name)}">
            <span class="check-dot">+</span>
            <span class="t-name">${escapeHtml(item.name)}</span>
          </li>
        `;
      })
      .join("");
  } else {
    extraWrap.classList.add("hidden");
    extraList.innerHTML = "";
  }

  document.getElementById("clearTemplatesBtn").classList.toggle("hidden", state.templates.size === 0);
}

function buildSchoolRowHtml(row, idx) {
  const schoolName = cleanStr(row["School Name"]);
  const volunteer = cleanStr(row["Volunteer Name"]);
  const volunteerEmail = cleanStr(row["Volunteer Email"]);
  const comms = cleanStr(row["Comms Name"]);
  const commsEmail = cleanStr(row["Comms Email"]);
  const bullets = formatIncentives(row["Incentives"]);
  const bulletCount = bullets ? bullets.split("\n").length : 0;
  const friendlyUrl = normalizeHttpUrl(row["Friendly URL"]);
  const driveUrl = normalizeHttpUrl(row["Google Drive Folder Link"]);
  const modCount = row._modifiedCols ? row._modifiedCols.size : 0;
  const isPreviewing = state.preview.schoolIdx === idx;

  return `
    <tr data-school-row="${idx}" class="${isPreviewing ? "is-previewing-row" : ""}">
      <td class="col-check">
        <input type="checkbox" class="school-row-check" data-idx="${idx}" ${row._selected ? "checked" : ""} aria-label="Select ${escapeHtml(schoolName)}" />
      </td>
      <td>
        <div class="school-title-wrap">
          <span class="school-title">${escapeHtml(schoolName || "Unnamed School")}</span>
          ${modCount > 0 ? `<span class="edited-row-pill" title="${modCount} inline override(s) applied">Edited (${modCount})</span>` : ""}
        </div>
      </td>
      <td>
        <div class="mini-meta">
          <div><strong>Volunteer:</strong> ${escapeHtml(volunteer || "—")}${volunteerEmail ? ` <span class="contact-email">${escapeHtml(volunteerEmail)}</span>` : ""}</div>
          <div><strong>Comms:</strong> ${escapeHtml(comms || "—")}${commsEmail ? ` <span class="contact-email">${escapeHtml(commsEmail)}</span>` : ""}</div>
        </div>
      </td>
      <td>
        <div class="date-grid">
          <span>Email 1 / Staff:</span><span>${escapeHtml(formatDateText(row["Save the Date"]) || "—")}</span>
          <span>Email 2 (Kickoff):</span><span>${escapeHtml(formatDateText(row["Kickoff Date"]) || "—")}</span>
          <span>Email 3 (Mid):</span><span>${escapeHtml(formatDateText(row["Mid Event"]) || "—")}</span>
          <span>Email 4 (Last):</span><span>${escapeHtml(formatDateText(row["Last Chance"]) || "—")}</span>
        </div>
      </td>
      <td>
        <div class="date-grid">
          <span>Save Date:</span><span>${escapeHtml(formatDateText(row["Save the Date Teacher Date"]) || "—")}</span>
          <span>Mid Event:</span><span>${escapeHtml(formatDateText(row["Mid Event Teacher Date"]) || "—")}</span>
          <span>Last Chance:</span><span>${escapeHtml(formatDateText(row["Last Chance Teacher Date"]) || "—")}</span>
        </div>
      </td>
      <td>
        <span class="due-pill">${escapeHtml(formatDateText(row["Donations Due Date"]) || "—")}</span>
      </td>
      <td>
        ${
          bulletCount > 0
            ? `<details class="incentive-details">
                <summary>${bulletCount} bulleted line${bulletCount === 1 ? "" : "s"}</summary>
                <div class="incentive-preview">${escapeHtml(bullets)}</div>
              </details>`
            : `<span class="mini-meta">No incentives</span>`
        }
        <div class="link-badges">
          ${
            friendlyUrl
              ? `<a class="mini-tag" href="${escapeHtml(friendlyUrl)}" target="_blank" rel="noopener noreferrer">Friendly URL ↗</a>`
              : `<span class="mini-tag missing">No URL</span>`
          }
          ${
            driveUrl
              ? `<a class="mini-tag" href="${escapeHtml(driveUrl)}" target="_blank" rel="noopener noreferrer">Drive Folder ↗</a>`
              : `<span class="mini-tag missing">No Drive Link</span>`
          }
        </div>
      </td>
      <td>
        <button type="button" class="btn btn-ghost btn-sm open-school-preview-btn" data-idx="${idx}">
          Live Preview
        </button>
      </td>
    </tr>
  `;
}

function renderSchoolsTable() {
  const emptyEl = document.getElementById("emptyPreviewState");
  const wrapEl = document.getElementById("schoolsTableWrap");
  const tbody = document.getElementById("schoolsTableBody");

  if (state.schools.length === 0) {
    emptyEl.classList.remove("hidden");
    wrapEl.classList.add("hidden");
    return;
  }

  emptyEl.classList.add("hidden");
  wrapEl.classList.remove("hidden");
  tbody.innerHTML = state.schools.map((row, idx) => buildSchoolRowHtml(row, idx)).join("");
  syncSelectedSchoolsCount();
}

function refreshSingleSchoolTableRow(idx) {
  const tr = document.querySelector(`#schoolsTableBody tr[data-school-row="${idx}"]`);
  if (!tr || !state.schools[idx]) return;
  const temp = document.createElement("tbody");
  temp.innerHTML = buildSchoolRowHtml(state.schools[idx], idx).trim();
  const nextTr = temp.firstElementChild;
  if (nextTr) tr.replaceWith(nextTr);
}

function updatePreviewingRowHighlight() {
  document.querySelectorAll("#schoolsTableBody tr[data-school-row]").forEach((tr) => {
    const rIdx = Number(tr.getAttribute("data-school-row"));
    tr.classList.toggle("is-previewing-row", rIdx === state.preview.schoolIdx);
  });
}

function syncSelectedSchoolsCount() {
  const selected = state.schools.filter((s) => s._selected).length;
  document.getElementById("selectedSchoolsCount").textContent = String(selected);
  const allCheck = document.getElementById("selectAllSchools");
  allCheck.checked = state.schools.length > 0 && selected === state.schools.length;
  allCheck.indeterminate = selected > 0 && selected < state.schools.length;
  updateGenerateButtonState();
}

function updateGenerateButtonState() {
  const selectedCount = state.schools.filter((s) => s._selected).length;
  const enabledTemplatesCount = getOrderedTemplates({ includeDisabledGroups: false }).length;
  const btn = document.getElementById("generateBtn");
  const label = document.getElementById("generateBtnLabel");

  btn.disabled = state.isGenerating || selectedCount === 0 || enabledTemplatesCount === 0;
  if (selectedCount > 0 && enabledTemplatesCount > 0) {
    const baseCount = selectedCount * enabledTemplatesCount;
    if (state.outputFormat === "both") {
      const totalFiles = baseCount * 2;
      label.textContent = `Generate ${totalFiles} Files (.docx + .pdf)`;
    } else if (state.outputFormat === "pdf") {
      label.textContent = `Generate ${baseCount} PDF${baseCount === 1 ? "" : "s"} (.pdf)`;
    } else {
      label.textContent = `Generate ${baseCount} Document${baseCount === 1 ? "" : "s"} (.docx)`;
    }
  } else {
    label.textContent = "Generate Documents";
  }
}

// ---------------- Live Preview Studio & Inline Field Editor ----------------

function clearGeneratedOutputs() {
  state.generatedSchools = [];
  state.allZipBlob = null;
  const outputSec = document.getElementById("outputSection");
  const folderBanner = document.getElementById("folderSaveBanner");
  const outputList = document.getElementById("outputSchoolsList");
  if (outputSec) outputSec.classList.add("hidden");
  if (folderBanner) folderBanner.classList.add("hidden");
  if (outputList) outputList.innerHTML = "";
}

function showUploadError(message, targetId = "excelStatus") {
  const statusEl = document.getElementById(targetId);
  if (!statusEl) return;
  statusEl.classList.remove("hidden", "status-ok", "status-warn", "status-info");
  statusEl.classList.add("status-err");
  statusEl.textContent = message;
}

function showUploadInfo(message, targetId = "excelStatus") {
  const statusEl = document.getElementById(targetId);
  if (!statusEl) return;
  statusEl.classList.remove("hidden", "status-ok", "status-warn", "status-err");
  statusEl.classList.add("status-info");
  statusEl.textContent = message;
}

function clearUploadStatus(targetId) {
  const statusEl = document.getElementById(targetId);
  if (!statusEl) return;
  statusEl.classList.add("hidden");
  statusEl.classList.remove("status-ok", "status-warn", "status-err", "status-info");
  statusEl.textContent = "";
}

function syncDefaultActionButtons() {
  const manifest = typeof getDefaultManifest === "function" ? getDefaultManifest() : null;
  const excelBtn = document.getElementById("loadDefaultExcelBtn");
  const templatesBtn = document.getElementById("loadDefaultTemplatesBtn");

  if (excelBtn) {
    const showExcel =
      Boolean(manifest) &&
      (state.schools.length === 0 || state.defaults.excelLoadedByUser) &&
      !state.defaults.loadingExcel;
    excelBtn.classList.toggle("hidden", !showExcel);
  }

  if (templatesBtn) {
    const showTemplates =
      Boolean(manifest) &&
      (state.templates.size === 0 || state.defaults.templatesLoadedByUser) &&
      !state.defaults.loadingTemplates;
    templatesBtn.classList.toggle("hidden", !showTemplates);
  }
}

function renderExcelLoadStatus(
  fileName,
  selectedSheetName,
  schoolCount,
  missingCols,
  { isDefault = false } = {}
) {
  document.getElementById("excelFileName").textContent = fileName;
  const prefix = isDefault ? "Default · " : "";
  document.getElementById("excelMeta").textContent =
    `${prefix}Sheet: "${selectedSheetName}" · ${schoolCount} school${schoolCount === 1 ? "" : "s"} found`;

  const statusEl = document.getElementById("excelStatus");
  statusEl.classList.remove("hidden", "status-ok", "status-warn", "status-err");

  if (schoolCount === 0) {
    statusEl.classList.add("status-err");
    statusEl.textContent = "No rows with a non-empty 'School Name' column were found.";
  } else if (missingCols.length > 0) {
    statusEl.classList.add("status-warn");
    statusEl.textContent = `Loaded ${schoolCount} schools. Missing column(s): ${missingCols.join(", ")}`;
  } else {
    statusEl.classList.add("status-ok");
    statusEl.textContent = `Loaded ${schoolCount} school${schoolCount === 1 ? "" : "s"} — all 14 core merge columns verified.`;
  }
}

function revokeActivePreviewBlobs() {
  for (const url of state.preview.activeBlobUrls) {
    try {
      URL.revokeObjectURL(url);
    } catch (_) {
      // Ignore already revoked URLs
    }
  }
  state.preview.activeBlobUrls = [];
}

function setSyncStatus(mode, text) {
  const wrap = document.getElementById("previewSyncStatus");
  const label = document.getElementById("previewSyncLabel");
  wrap.classList.remove("is-rendering", "is-error");
  if (mode === "rendering") wrap.classList.add("is-rendering");
  if (mode === "error") wrap.classList.add("is-error");
  label.textContent = text;
}

function formatSchoolDropdownLabel(row, idx) {
  const name = cleanStr(row["School Name"]) || `School ${idx + 1}`;
  const modCount = row._modifiedCols ? row._modifiedCols.size : 0;
  const suffix = modCount > 0 ? ` • (${modCount} edited)` : "";
  return name + suffix;
}

function updateActiveSchoolDropdownLabel(idx) {
  const schoolSelect = document.getElementById("previewSchoolSelect");
  const row = state.schools[idx];
  if (!schoolSelect || !row) return;
  const opt =
    (schoolSelect.options && schoolSelect.options[idx]) ||
    (typeof schoolSelect.querySelector === "function"
      ? schoolSelect.querySelector(`option[value="${idx}"]`)
      : null);
  if (opt) {
    opt.textContent = formatSchoolDropdownLabel(row, idx);
  } else {
    syncSchoolDropdownOptions();
  }
}

function syncSchoolDropdownOptions() {
  const schoolSelect = document.getElementById("previewSchoolSelect");
  if (state.schools.length === 0) {
    schoolSelect.disabled = true;
    schoolSelect.innerHTML = `<option value="">Upload Comms Merge.xlsx first...</option>`;
    return;
  }

  if (state.preview.schoolIdx < 0 || state.preview.schoolIdx >= state.schools.length) {
    state.preview.schoolIdx = 0;
  }

  schoolSelect.disabled = false;
  schoolSelect.innerHTML = state.schools
    .map((row, idx) => {
      return `<option value="${idx}" ${idx === state.preview.schoolIdx ? "selected" : ""}>${escapeHtml(formatSchoolDropdownLabel(row, idx))}</option>`;
    })
    .join("");
}

function syncTemplateDropdownOptions() {
  const tmplSelect = document.getElementById("previewTemplateSelect");
  const prevBtn = document.getElementById("prevTemplateBtn");
  const nextBtn = document.getElementById("nextTemplateBtn");

  const allTemplates = getOrderedTemplates({ includeDisabledGroups: true });
  if (allTemplates.length === 0) {
    state.preview.templateId = "";
    tmplSelect.disabled = true;
    prevBtn.disabled = true;
    nextBtn.disabled = true;
    tmplSelect.innerHTML = `<option value="">Upload .docx templates first...</option>`;
    return;
  }

  if (!state.templates.has(state.preview.templateId)) {
    state.preview.templateId = allTemplates[0].id;
  }

  const groups = [
    { key: "school", label: "School Package Templates (School/)" },
    { key: "secretary", label: "Secretary Emails (School/Secretary Emails/)" },
    { key: "extra", label: "Additional Custom Templates" },
  ];

  const htmlGroups = [];
  for (const g of groups) {
    const items = allTemplates.filter((t) => t.category === g.key);
    if (items.length === 0) continue;
    const opts = items
      .map(
        (t) =>
          `<option value="${escapeHtml(t.id)}" ${t.id === state.preview.templateId ? "selected" : ""}>${escapeHtml(t.name)}</option>`
      )
      .join("");
    htmlGroups.push(`<optgroup label="${escapeHtml(g.label)}">${opts}</optgroup>`);
  }

  tmplSelect.disabled = false;
  tmplSelect.innerHTML = htmlGroups.join("");
  prevBtn.disabled = allTemplates.length <= 1;
  nextBtn.disabled = allTemplates.length <= 1;
}

function populateEditorInputsList(inputs, row) {
  if (!row) {
    inputs.forEach((inp) => {
      inp.value = "";
      inp.disabled = true;
      inp.closest(".editor-field")?.classList.remove("is-modified");
    });
    return;
  }

  inputs.forEach((inp) => {
    inp.disabled = false;
    const col = inp.getAttribute("data-col");
    const isDate = inp.getAttribute("data-kind") === "date";
    inp.value = isDate ? toIsoDateInputValue(row[col]) : cleanStr(row[col]);
    inp.closest(".editor-field")?.classList.toggle("is-modified", row._modifiedCols.has(col));
  });
}

function populateEditorInputsForActiveSchool() {
  const hasSchools = state.schools.length > 0;
  const noticeEl = document.getElementById("editorNoSchoolNotice");
  const fieldsContainer = document.getElementById("editorFieldsContainer");
  const modBadge = document.getElementById("editorModifiedBadge");
  const resetBtn = document.getElementById("resetSchoolBtn");

  noticeEl.classList.toggle("hidden", hasSchools);
  fieldsContainer.classList.toggle("editor-disabled", !hasSchools);

  const inputs = fieldsContainer.querySelectorAll("[data-col]");
  if (!hasSchools) {
    populateEditorInputsList(inputs, null);
    modBadge.classList.add("hidden");
    resetBtn.classList.add("hidden");
    return;
  }

  const row = state.schools[state.preview.schoolIdx];
  populateEditorInputsList(inputs, row);
  updateEditorModifiedSummary(row);
}

function updateEditorModifiedSummary(row) {
  const modBadge = document.getElementById("editorModifiedBadge");
  const resetBtn = document.getElementById("resetSchoolBtn");
  const modCount = row && row._modifiedCols ? row._modifiedCols.size : 0;

  if (modCount > 0) {
    modBadge.textContent = `${modCount} edited`;
    modBadge.classList.remove("hidden");
    resetBtn.classList.remove("hidden");
  } else {
    modBadge.classList.add("hidden");
    resetBtn.classList.add("hidden");
  }
}

function updateStudioPathBar() {
  const pathBar = document.getElementById("studioPathBar");
  const pathText = document.getElementById("previewOutputPathText");
  const dlBtn = document.getElementById("downloadSinglePreviewBtn");
  const dlPdfBtn = document.getElementById("downloadSinglePreviewPdfBtn");

  const tmpl = state.templates.get(state.preview.templateId);
  if (!tmpl) {
    pathBar.classList.add("hidden");
    dlBtn.disabled = true;
    dlPdfBtn.disabled = true;
    return;
  }

  pathBar.classList.remove("hidden");
  dlBtn.disabled = false;
  dlPdfBtn.disabled = false;

  const row = state.schools[state.preview.schoolIdx] || null;
  const mergeInfo = row ? buildReplacements(row, state.excelDateColumns) : null;
  const spec = resolveOutputFileSpec(tmpl, row, mergeInfo);
  if (state.outputFormat === "pdf") {
    pathText.textContent = spec.pdfFullRelPath;
  } else if (state.outputFormat === "both") {
    pathText.textContent = `${spec.fullRelPath}  +  .pdf`;
  } else {
    pathText.textContent = spec.fullRelPath;
  }
}

function renderExtraEditorFieldsForActiveTemplate(analysis) {
  const groupEl = document.getElementById("extraMergeFieldsGroup");
  const listEl = document.getElementById("extraMergeFieldsList");
  if (!groupEl || !listEl) return;

  const extraByCol = new Map();
  for (const item of (analysis && analysis.matched) || []) {
    if (item.isExtra && !extraByCol.has(item.col)) {
      extraByCol.set(item.col, item);
    }
  }

  if (extraByCol.size === 0) {
    groupEl.classList.add("hidden");
    listEl.innerHTML = "";
    return;
  }

  const htmlParts = [];
  for (const { col, token, isDate } of extraByCol.values()) {
    const escapedCol = escapeHtml(col);
    const escapedToken = escapeHtml(token);
    if (isDate) {
      htmlParts.push(
        `<label class="editor-field"><span>${escapedCol} <code>${escapedToken}</code></span><input type="date" data-col="${escapedCol}" data-kind="date" /></label>`
      );
    } else {
      htmlParts.push(
        `<label class="editor-field"><span>${escapedCol} <code>${escapedToken}</code></span><input type="text" data-col="${escapedCol}" placeholder="${escapedCol}" /></label>`
      );
    }
  }

  listEl.innerHTML = htmlParts.join("");
  groupEl.classList.remove("hidden");
  const row = state.schools[state.preview.schoolIdx] || null;
  populateEditorInputsList(listEl.querySelectorAll("[data-col]"), row);
}

async function updateStudioMergeFieldsBar() {
  const barEl = document.getElementById("studioMergeFieldsBar");
  const listEl = document.getElementById("studioMergeFieldsList");
  const extraGroupEl = document.getElementById("extraMergeFieldsGroup");
  const extraListEl = document.getElementById("extraMergeFieldsList");
  if (!barEl || !listEl) return;

  const tmpl = state.templates.get(state.preview.templateId);
  if (!tmpl) {
    barEl.classList.add("hidden");
    listEl.innerHTML = "";
    if (extraGroupEl) extraGroupEl.classList.add("hidden");
    if (extraListEl) extraListEl.innerHTML = "";
    return;
  }

  let placeholders = tmpl.placeholders;
  let hyperlinkFlags = tmpl.hyperlinkFlags;
  if (!Array.isArray(placeholders) || !hyperlinkFlags) {
    try {
      const cache = await getOrCreateTemplateCache(tmpl);
      placeholders = (cache && cache.placeholders) || [];
      hyperlinkFlags = (cache && cache.hyperlinkFlags) || {
        hasFriendlyUrlLink: false,
        hasDriveFolderLink: false,
      };
    } catch (err) {
      console.error("Failed to inspect template placeholders:", err);
      placeholders = placeholders || [];
      hyperlinkFlags = hyperlinkFlags || {
        hasFriendlyUrlLink: false,
        hasDriveFolderLink: false,
      };
    }
    if (state.preview.templateId !== tmpl.id) return;
  }

  barEl.classList.remove("hidden");

  const hasAnyLinkPlaceholder = Boolean(
    hyperlinkFlags.hasFriendlyUrlLink || hyperlinkFlags.hasDriveFolderLink
  );

  if (placeholders.length === 0 && !hasAnyLinkPlaceholder) {
    listEl.innerHTML =
      `<span class="merge-bar-empty">No <code>{{...}}</code> text placeholders in this template</span>`;
    renderExtraEditorFieldsForActiveTemplate({ matched: [], unmatched: [] });
    return;
  }

  const hasExcel = state.schools.length > 0 || state.excelColumns.length > 0;
  if (!hasExcel) {
    const neutralPills = placeholders.map(
      (tok) =>
        `<span class="merge-pill merge-pill-neutral"><code>${escapeHtml(tok)}</code></span>`
    );
    if (hyperlinkFlags.hasFriendlyUrlLink) {
      neutralPills.push(
        `<span class="merge-pill merge-pill-neutral" title="Hyperlink placeholder: https://replace-me"><code>Link: Friendly URL</code></span>`
      );
    }
    if (hyperlinkFlags.hasDriveFolderLink) {
      neutralPills.push(
        `<span class="merge-pill merge-pill-neutral" title="Hyperlink placeholder: https://replace-google-folder"><code>Link: Drive Folder</code></span>`
      );
    }
    listEl.innerHTML = `${neutralPills.join("")}<span class="merge-bar-empty">Load Excel to match</span>`;
    renderExtraEditorFieldsForActiveTemplate({ matched: [], unmatched: [] });
    return;
  }

  const row = state.schools[state.preview.schoolIdx] || null;
  const analysis = analyzeTemplateMergeFields(
    placeholders,
    row,
    state.excelColumns,
    state.excelDateColumns
  );

  const pills = [];
  for (const m of analysis.matched) {
    pills.push(
      `<span class="merge-pill merge-pill-matched" title="Matched to Excel column: ${escapeHtml(m.col)}">✓ <code>${escapeHtml(m.token)}</code></span>`
    );
  }
  for (const u of analysis.unmatched) {
    pills.push(
      `<span class="merge-pill merge-pill-unmatched" title="No matching Excel column found — left untouched in output">⚠ <code>${escapeHtml(u.token)}</code> (no Excel match)</span>`
    );
  }
  if (hyperlinkFlags.hasFriendlyUrlLink) {
    const hasFriendly = Boolean(row && normalizeHttpUrl(row["Friendly URL"]));
    pills.push(
      hasFriendly
        ? `<span class="merge-pill merge-pill-matched" title="Hyperlink https://replace-me will point to Friendly URL">✓ <code>Link: Friendly URL</code></span>`
        : `<span class="merge-pill merge-pill-unmatched" title="Friendly URL is blank for this school — https://replace-me left unchanged">⚠ <code>Link: Friendly URL</code> (blank)</span>`
    );
  }
  if (hyperlinkFlags.hasDriveFolderLink) {
    const hasDrive = Boolean(row && normalizeHttpUrl(row["Google Drive Folder Link"]));
    pills.push(
      hasDrive
        ? `<span class="merge-pill merge-pill-matched" title="Hyperlink https://replace-google-folder will point to Google Drive Folder Link">✓ <code>Link: Drive Folder</code></span>`
        : `<span class="merge-pill merge-pill-unmatched" title="Google Drive Folder Link is blank for this school — https://replace-google-folder left unchanged">⚠ <code>Link: Drive Folder</code> (blank)</span>`
    );
  }
  listEl.innerHTML = pills.join("");
  renderExtraEditorFieldsForActiveTemplate(analysis);
}

function syncLiveStudioControls({ reloadEditor = true, triggerRender = true } = {}) {
  syncSchoolDropdownOptions();
  syncTemplateDropdownOptions();
  renderTemplateChecklists();
  updatePreviewingRowHighlight();

  const hasTemplate = state.templates.size > 0 && state.templates.has(state.preview.templateId);
  document.getElementById("studioEmptyState").classList.toggle("hidden", hasTemplate);
  document.getElementById("studioWorkspace").classList.toggle("hidden", !hasTemplate);

  if (reloadEditor) {
    populateEditorInputsForActiveSchool();
  }
  updateStudioPathBar();
  updateStudioMergeFieldsBar();

  if (triggerRender && hasTemplate) {
    renderLivePreviewNow();
  }
}

function scheduleLivePreviewRender(delayMs = 130) {
  if (state.preview.debounceTimer) {
    clearTimeout(state.preview.debounceTimer);
  }
  setSyncStatus("rendering", "Updating preview...");
  state.preview.debounceTimer = setTimeout(() => {
    state.preview.debounceTimer = null;
    renderLivePreviewNow();
  }, delayMs);
}

const PREVIEW_SHADOW_BASE_CSS = `
  :host { display: block; }
  .docx-render-stage .docx-wrapper {
    background: #ebe7e4 !important;
    padding: 1.25rem !important;
  }
  .docx-render-stage .docx-wrapper > section.docx {
    box-shadow: 0 6px 24px rgba(28, 25, 23, 0.14) !important;
    border-radius: 3px;
    margin-bottom: 1.25rem !important;
  }
  .docx-render-stage .docx a[href] {
    color: #1d4ed8;
    text-decoration: underline;
  }
  .docx-render-stage.fit-width .docx-wrapper > section.docx {
    width: 100% !important;
    max-width: 816px !important;
    min-height: auto !important;
    padding-left: clamp(1.25rem, 5vw, 4.5rem) !important;
    padding-right: clamp(1.25rem, 5vw, 4.5rem) !important;
  }
  .docx-render-stage.fit-width .docx img {
    max-width: 100% !important;
    height: auto !important;
  }
  .docx-render-stage.fit-width .docx table {
    max-width: 100% !important;
  }
`;

function ensureFallbackStageStyles() {
  if (
    !document.head ||
    typeof document.head.appendChild !== "function" ||
    (typeof document.querySelector === "function" && document.getElementById("docxFallbackBaseStyle"))
  ) {
    return;
  }
  const baseStyle = document.createElement("style");
  baseStyle.id = "docxFallbackBaseStyle";
  baseStyle.textContent = PREVIEW_SHADOW_BASE_CSS;
  document.head.appendChild(baseStyle);
}

function getPreviewStageContainers() {
  const docPane = document.getElementById("studioDocPane");
  const fontStyleEl = document.getElementById("docxFontStyleContainer");
  if (!docPane) {
    return {
      docPane: null,
      fontStyleEl,
      styleEl: document.getElementById("docxStyleContainer"),
      renderEl: document.getElementById("docxRenderContainer"),
    };
  }

  // Isolate docx-preview injected styles inside a Shadow DOM when supported
  if (typeof docPane.attachShadow === "function") {
    let shadow = docPane.shadowRoot;
    if (!shadow) {
      shadow = docPane.attachShadow({ mode: "open" });
      const baseStyle = document.createElement("style");
      baseStyle.textContent = PREVIEW_SHADOW_BASE_CSS;
      const styleEl = document.createElement("div");
      styleEl.id = "docxStyleContainer";
      const renderEl = document.createElement("div");
      renderEl.id = "docxRenderContainer";
      renderEl.className = `docx-render-stage${state.preview.fitWidth ? " fit-width" : ""}`;
      shadow.appendChild(baseStyle);
      shadow.appendChild(styleEl);
      shadow.appendChild(renderEl);
      if (typeof docPane.replaceChildren === "function") {
        docPane.replaceChildren();
      }
    }
    return {
      docPane,
      fontStyleEl,
      styleEl: shadow.getElementById("docxStyleContainer"),
      renderEl: shadow.getElementById("docxRenderContainer"),
    };
  }

  ensureFallbackStageStyles();
  return {
    docPane,
    fontStyleEl,
    styleEl: document.getElementById("docxStyleContainer"),
    renderEl: document.getElementById("docxRenderContainer"),
  };
}

async function renderLivePreviewNow() {
  const tmpl = state.templates.get(state.preview.templateId);
  const { docPane, fontStyleEl, styleEl, renderEl } = getPreviewStageContainers();

  if (!tmpl || typeof window.docx === "undefined") return;

  const seq = ++state.preview.renderSeq;
  const sameTemplate = state.preview.lastRenderedTemplateId === tmpl.id;
  const savedScrollTop = sameTemplate ? docPane.scrollTop : 0;

  setSyncStatus("rendering", "Rendering Word preview...");

  try {
    const row = state.schools[state.preview.schoolIdx] || null;
    let docBytes;
    if (row) {
      const mergeInfo = buildReplacements(row, state.excelDateColumns);
      const cachedTemplate = await getOrCreateTemplateCache(tmpl);
      docBytes = await generateMergedDocx(tmpl.buf, mergeInfo, {
        previewFast: true,
        cachedTemplate,
      });
    } else {
      docBytes = tmpl.buf;
    }

    if (seq !== state.preview.renderSeq) return;

    // Render into off-DOM staging containers first so swapping is flicker-free
    const stagingBody = document.createElement("div");
    const stagingStyle = document.createElement("div");

    await window.docx.renderAsync(docBytes, stagingBody, stagingStyle, {
      className: "docx",
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      renderHeaders: true,
      renderFooters: true,
    });

    if (seq !== state.preview.renderSeq) {
      // Discard stale render's blob URLs immediately
      collectBlobUrlsFromContainers(stagingBody, stagingStyle).forEach((u) => {
        try {
          URL.revokeObjectURL(u);
        } catch (_) {}
      });
      return;
    }

    // Enhance hyperlinks inside rendered preview so they open safely in a new tab
    stagingBody.querySelectorAll("a[href]").forEach((a) => {
      const href = (a.getAttribute("href") || "").trim();
      if (!isSafePreviewHref(href)) {
        a.removeAttribute("href");
        a.removeAttribute("target");
        a.removeAttribute("title");
        return;
      }
      a.setAttribute("target", "_blank");
      a.setAttribute("rel", "noopener noreferrer");
      a.setAttribute("title", `Opens: ${href}`);
    });

    // Hoist @font-face rules to light DOM because browsers ignore @font-face inside Shadow DOM
    const stagedStyleNodes = Array.from(stagingStyle.childNodes || []);
    const fontFaceNodes = [];
    const scopedStyleNodes = [];
    for (const node of stagedStyleNodes) {
      if ((node.textContent || "").includes("@font-face")) {
        fontFaceNodes.push(node);
      } else {
        scopedStyleNodes.push(node);
      }
    }

    revokeActivePreviewBlobs();
    if (fontStyleEl && typeof fontStyleEl.replaceChildren === "function") {
      fontStyleEl.replaceChildren(...fontFaceNodes);
      styleEl.replaceChildren(...scopedStyleNodes);
    } else {
      styleEl.replaceChildren(...stagedStyleNodes);
    }
    renderEl.replaceChildren(...stagingBody.childNodes);
    state.preview.activeBlobUrls = collectBlobUrlsFromContainers(renderEl, styleEl, fontStyleEl);
    state.preview.lastRenderedTemplateId = tmpl.id;

    docPane.scrollTop = savedScrollTop;
    setSyncStatus("ok", row ? "Live merged preview up to date" : "Showing raw template");
  } catch (err) {
    if (seq !== state.preview.renderSeq) return;
    console.error("Live preview render failed:", err);
    setSyncStatus("error", `Preview error: ${err.message || err}`);
  }
}

function handleInlineEditorInput(inputEl) {
  const row = state.schools[state.preview.schoolIdx];
  if (!row) return;

  const col = inputEl.getAttribute("data-col");
  const isDate = inputEl.getAttribute("data-kind") === "date";
  const rawVal = inputEl.value;

  if (isDate) {
    const origIso = toIsoDateInputValue(row._original[col]);
    const nextIso = rawVal.trim();
    if (nextIso === origIso) {
      row[col] = row._original[col];
      row._modifiedCols.delete(col);
    } else {
      row[col] = nextIso || null;
      row._modifiedCols.add(col);
    }
  } else {
    const origStr = cleanStr(row._original[col]);
    const nextStr = cleanStr(rawVal);
    if (nextStr === origStr) {
      row[col] = row._original[col];
      row._modifiedCols.delete(col);
    } else {
      row[col] = rawVal;
      row._modifiedCols.add(col);
    }
  }

  clearGeneratedOutputs();
  inputEl.closest(".editor-field")?.classList.toggle("is-modified", row._modifiedCols.has(col));
  updateEditorModifiedSummary(row);
  refreshSingleSchoolTableRow(state.preview.schoolIdx);
  updateActiveSchoolDropdownLabel(state.preview.schoolIdx);
  updateStudioPathBar();
  scheduleLivePreviewRender(130);
  if (typeof scheduleOutlookQueueRebuild === "function") {
    scheduleOutlookQueueRebuild();
  }
}

function resetActiveSchoolOverrides() {
  const row = state.schools[state.preview.schoolIdx];
  if (!row || !row._original) return;

  for (const col of Array.from(row._modifiedCols)) {
    row[col] = row._original[col];
  }
  row._modifiedCols.clear();

  clearGeneratedOutputs();
  populateEditorInputsForActiveSchool();
  refreshSingleSchoolTableRow(state.preview.schoolIdx);
  updateActiveSchoolDropdownLabel(state.preview.schoolIdx);
  updateStudioPathBar();
  renderLivePreviewNow();
  if (typeof scheduleOutlookQueueRebuild === "function") {
    scheduleOutlookQueueRebuild();
  }
}

function openStudioForSchoolAndTemplate(schoolIdx, templateId = null) {
  if (typeof schoolIdx === "number" && schoolIdx >= 0 && schoolIdx < state.schools.length) {
    state.preview.schoolIdx = schoolIdx;
  }
  if (templateId && state.templates.has(templateId)) {
    state.preview.templateId = templateId;
  }
  syncLiveStudioControls({ reloadEditor: true, triggerRender: true });
  document.getElementById("liveStudioSection").scrollIntoView({ behavior: "smooth", block: "start" });
}

function renderFileGroupListHtml(filesWithIndices, sIdx) {
  return `
    <ul class="file-list">
      ${filesWithIndices
        .map(
          ({ f, fIdx }) => `
          <li class="file-row">
            <div class="file-row-info">
              <span class="ext-badge ext-${escapeHtml(f.ext || "docx")}">${escapeHtml((f.ext || "docx").toUpperCase())}</span>
              <span class="file-row-name" title="${escapeHtml(f.relPath)}">${escapeHtml(f.name)}</span>
            </div>
            <div class="file-row-actions">
              <button type="button" class="btn btn-ghost btn-sm preview-generated-docx" data-sidx="${sIdx}" data-fidx="${fIdx}">
                Preview
              </button>
              <button type="button" class="btn btn-ghost btn-sm download-single-docx" data-sidx="${sIdx}" data-fidx="${fIdx}">
                Download
              </button>
            </div>
          </li>
        `
        )
        .join("")}
    </ul>
  `;
}

function renderOutputSection() {
  const summaryEl = document.getElementById("outputSummaryText");
  const listEl = document.getElementById("outputSchoolsList");
  const saveFolderBtn = document.getElementById("saveToFolderBtn");

  const totalFiles = state.generatedSchools.reduce((sum, s) => sum + s.files.length, 0);
  const docxCount = state.generatedSchools.reduce(
    (sum, s) => sum + s.files.filter((f) => f.ext !== "pdf").length,
    0
  );
  const pdfCount = totalFiles - docxCount;

  const breakdownParts = [];
  if (docxCount > 0) breakdownParts.push(`${docxCount} Word (.docx)`);
  if (pdfCount > 0) breakdownParts.push(`${pdfCount} PDF (.pdf)`);

  summaryEl.textContent = `Generated ${totalFiles} file${totalFiles === 1 ? "" : "s"} (${breakdownParts.join(" + ")}) organized into ${state.generatedSchools.length} school folder${state.generatedSchools.length === 1 ? "" : "s"}.`;

  if (typeof window.showDirectoryPicker === "function") {
    saveFolderBtn.classList.remove("hidden");
  }

  listEl.innerHTML = state.generatedSchools
    .map((school, sIdx) => {
      const indexedFiles = school.files.map((f, fIdx) => ({ f, fIdx }));
      const rootFiles = indexedFiles.filter(({ f }) => !f.subfolder);
      const secFiles = indexedFiles.filter(({ f }) => f.subfolder === "Secretary Emails");

      return `
        <div class="school-output-card">
          <div class="school-output-header">
            <div class="school-output-title">
              <span class="folder-icon" aria-hidden="true">📁</span>
              <span>${escapeHtml(school.folderName)}</span>
              <span class="count-pill">${school.files.length} files</span>
            </div>
            <button type="button" class="btn btn-secondary btn-sm download-school-zip" data-sidx="${sIdx}">
              Download School .zip
            </button>
          </div>

          ${rootFiles.length > 0 ? renderFileGroupListHtml(rootFiles, sIdx) : ""}

          ${
            secFiles.length > 0
              ? `
              <div class="subfolder-output-block">
                <div class="subfolder-output-header">
                  <span class="folder-icon" aria-hidden="true">📂</span>
                  <span>Secretary Emails/</span>
                  <span class="count-pill">${secFiles.length} files</span>
                </div>
                ${renderFileGroupListHtml(secFiles, sIdx)}
              </div>
            `
              : ""
          }
        </div>
      `;
    })
    .join("");
}
