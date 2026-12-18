/* KHC Communication Merge Studio — Live Preview Studio & Inline Field Editor */

const STUDIO_HYPERLINK_PILL_SPECS = [
  {
    flagKey: "hasFriendlyUrlLink",
    label: "Link: Friendly URL",
    col: "Friendly URL",
    placeholderUrl: HYPERLINK_PLACEHOLDER_TARGETS.friendlyUrl,
  },
  {
    flagKey: "hasDriveFolderLink",
    label: "Link: Drive Folder",
    col: "Google Drive Folder Link",
    placeholderUrl: HYPERLINK_PLACEHOLDER_TARGETS.driveLink,
  },
];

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
  const statusWrapper = document.getElementById("previewSyncStatus");
  const label = document.getElementById("previewSyncLabel");
  statusWrapper.classList.remove("is-rendering", "is-error");
  if (mode === "rendering") statusWrapper.classList.add("is-rendering");
  if (mode === "error") statusWrapper.classList.add("is-error");
  label.textContent = text;
}

function formatSchoolDropdownLabel(row, schoolIndex) {
  const name = cleanStr(row["School Name"]) || `School ${schoolIndex + 1}`;
  const modifiedColumnCount = row._modifiedCols ? row._modifiedCols.size : 0;
  const suffix = modifiedColumnCount > 0 ? ` • (${modifiedColumnCount} edited)` : "";
  return name + suffix;
}

function updateActiveSchoolDropdownLabel(schoolIndex) {
  const schoolSelect = document.getElementById("previewSchoolSelect");
  const row = state.schools[schoolIndex];
  if (!schoolSelect || !row) return;
  const matchingOption =
    Array.from(schoolSelect.options || []).find(
      (optionElement) => Number(optionElement.value) === schoolIndex
    ) ||
    (typeof schoolSelect.querySelector === "function"
      ? schoolSelect.querySelector(`option[value="${schoolIndex}"]`)
      : null);
  if (matchingOption) {
    matchingOption.textContent = formatSchoolDropdownLabel(row, schoolIndex);
  } else {
    syncSchoolDropdownOptions();
  }
}

function syncSchoolDropdownOptions() {
  const schoolSelect = document.getElementById("previewSchoolSelect");
  if (!schoolSelect) return;

  if (state.schools.length === 0) {
    state.preview.schoolIdx = -1;
    schoolSelect.disabled = true;
    schoolSelect.innerHTML = `<option value="">Upload KHC tracker spreadsheet (.xlsx) first...</option>`;
    return;
  }

  const selectedIndices = getSelectedSchoolIndices();
  if (selectedIndices.length === 0) {
    state.preview.schoolIdx = -1;
    schoolSelect.disabled = true;
    schoolSelect.innerHTML = `<option value="">Search and add a school above to preview...</option>`;
    return;
  }

  if (!selectedIndices.includes(state.preview.schoolIdx)) {
    state.preview.schoolIdx = selectedIndices[0];
  }

  schoolSelect.disabled = false;
  schoolSelect.innerHTML = selectedIndices
    .map((schoolIndex) => {
      const row = state.schools[schoolIndex];
      return `<option value="${schoolIndex}" ${schoolIndex === state.preview.schoolIdx ? "selected" : ""}>${escapeHtml(formatSchoolDropdownLabel(row, schoolIndex))}</option>`;
    })
    .join("");
}

function syncTemplateDropdownOptions() {
  const templateSelectElement = document.getElementById("previewTemplateSelect");
  const previousTemplateButton = document.getElementById("prevTemplateBtn");
  const nextTemplateButton = document.getElementById("nextTemplateBtn");

  const allTemplates = getOrderedTemplates({ includeDisabledGroups: true });
  if (allTemplates.length === 0) {
    state.preview.templateId = "";
    templateSelectElement.disabled = true;
    previousTemplateButton.disabled = true;
    nextTemplateButton.disabled = true;
    templateSelectElement.innerHTML = `<option value="">Upload .docx templates first...</option>`;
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
  for (const templateGroup of groups) {
    const items = allTemplates.filter(
      (templateRecord) => templateRecord.category === templateGroup.key
    );
    if (items.length === 0) continue;
    const optionsHtml = items
      .map(
        (templateRecord) =>
          `<option value="${escapeHtml(templateRecord.id)}" ${templateRecord.id === state.preview.templateId ? "selected" : ""}>${escapeHtml(templateRecord.name)}</option>`
      )
      .join("");
    htmlGroups.push(`<optgroup label="${escapeHtml(templateGroup.label)}">${optionsHtml}</optgroup>`);
  }

  templateSelectElement.disabled = false;
  templateSelectElement.innerHTML = htmlGroups.join("");
  previousTemplateButton.disabled = allTemplates.length <= 1;
  nextTemplateButton.disabled = allTemplates.length <= 1;
}

function populateEditorInputsList(inputs, row) {
  if (!row) {
    inputs.forEach((inputElement) => {
      inputElement.value = "";
      inputElement.disabled = true;
      inputElement.closest(".editor-field")?.classList.remove("is-modified");
    });
    return;
  }

  inputs.forEach((inputElement) => {
    inputElement.disabled = false;
    const columnName = inputElement.getAttribute("data-col");
    const isDate = inputElement.getAttribute("data-kind") === "date";
    inputElement.value = isDate ? toIsoDateInputValue(row[columnName]) : cleanStr(row[columnName]);
    inputElement
      .closest(".editor-field")
      ?.classList.toggle("is-modified", row._modifiedCols.has(columnName));
  });
}

function populateEditorInputsForActiveSchool() {
  const row = getActivePreviewSchool();
  const hasActiveSchool = Boolean(row);
  const noticeElement = document.getElementById("editorNoSchoolNotice");
  const fieldsContainer = document.getElementById("editorFieldsContainer");
  const modifiedBadgeElement = document.getElementById("editorModifiedBadge");
  const resetButton = document.getElementById("resetSchoolBtn");

  noticeElement.classList.toggle("hidden", hasActiveSchool);
  fieldsContainer.classList.toggle("editor-disabled", !hasActiveSchool);

  const inputs = fieldsContainer.querySelectorAll("[data-col]");
  if (!hasActiveSchool) {
    noticeElement.innerHTML =
      state.schools.length > 0
        ? `Previewing unmerged template. Search and add a <strong>school above</strong> to merge and edit fields live.`
        : `Previewing unmerged template. Load your <strong>KHC tracker spreadsheet (<code>.xlsx</code>)</strong> to edit school fields live.`;
    populateEditorInputsList(inputs, null);
    modifiedBadgeElement.classList.add("hidden");
    resetButton.classList.add("hidden");
    return;
  }

  populateEditorInputsList(inputs, row);
  updateEditorModifiedSummary(row);
}

function updateEditorModifiedSummary(row) {
  const modifiedBadgeElement = document.getElementById("editorModifiedBadge");
  const resetButton = document.getElementById("resetSchoolBtn");
  const modifiedColumnCount = row && row._modifiedCols ? row._modifiedCols.size : 0;

  if (modifiedColumnCount > 0) {
    modifiedBadgeElement.textContent = `${modifiedColumnCount} edited`;
    modifiedBadgeElement.classList.remove("hidden");
    resetButton.classList.remove("hidden");
  } else {
    modifiedBadgeElement.classList.add("hidden");
    resetButton.classList.add("hidden");
  }
}

function updateStudioPathBar() {
  const pathBar = document.getElementById("studioPathBar");
  const pathText = document.getElementById("previewOutputPathText");
  const downloadDocxButton = document.getElementById("downloadSinglePreviewBtn");
  const downloadPdfButton = document.getElementById("downloadSinglePreviewPdfBtn");

  const activeTemplate = state.templates.get(state.preview.templateId);
  if (!activeTemplate) {
    pathBar.classList.add("hidden");
    downloadDocxButton.disabled = true;
    downloadPdfButton.disabled = true;
    return;
  }

  pathBar.classList.remove("hidden");
  downloadDocxButton.disabled = false;
  downloadPdfButton.disabled = false;

  const row = getActivePreviewSchool();
  const mergeInfo = row ? buildReplacements(row, state.excelDateColumns) : null;
  const outputSpec = resolveOutputFileSpec(activeTemplate, row, mergeInfo);
  if (state.outputFormat === "pdf") {
    pathText.textContent = outputSpec.pdfFullRelPath;
  } else if (state.outputFormat === "both") {
    pathText.textContent = `${outputSpec.fullRelPath}  +  .pdf`;
  } else {
    pathText.textContent = outputSpec.fullRelPath;
  }
}

function renderExtraEditorFieldsForActiveTemplate(analysis) {
  const extraGroupElement = document.getElementById("extraMergeFieldsGroup");
  const listElement = document.getElementById("extraMergeFieldsList");
  if (!extraGroupElement || !listElement) return;

  const extraFieldsByColumn = new Map();
  for (const item of (analysis && analysis.matched) || []) {
    if (item.isExtra && !extraFieldsByColumn.has(item.col)) {
      extraFieldsByColumn.set(item.col, item);
    }
  }

  if (extraFieldsByColumn.size === 0) {
    extraGroupElement.classList.add("hidden");
    listElement.innerHTML = "";
    return;
  }

  const htmlParts = [];
  for (const { col, token, isDate } of extraFieldsByColumn.values()) {
    const escapedColumnName = escapeHtml(col);
    const escapedToken = escapeHtml(token);
    if (isDate) {
      htmlParts.push(
        `<label class="editor-field"><span>${escapedColumnName} <code>${escapedToken}</code></span><input type="date" data-col="${escapedColumnName}" data-kind="date" /></label>`
      );
    } else {
      htmlParts.push(
        `<label class="editor-field"><span>${escapedColumnName} <code>${escapedToken}</code></span><input type="text" data-col="${escapedColumnName}" placeholder="${escapedColumnName}" /></label>`
      );
    }
  }

  listElement.innerHTML = htmlParts.join("");
  extraGroupElement.classList.remove("hidden");
  const row = getActivePreviewSchool();
  populateEditorInputsList(listElement.querySelectorAll("[data-col]"), row);
}

async function updateStudioMergeFieldsBar() {
  const mergeFieldsBarElement = document.getElementById("studioMergeFieldsBar");
  const listElement = document.getElementById("studioMergeFieldsList");
  const extraGroupElement = document.getElementById("extraMergeFieldsGroup");
  const extraFieldsListElement = document.getElementById("extraMergeFieldsList");
  if (!mergeFieldsBarElement || !listElement) return;

  const activeTemplate = state.templates.get(state.preview.templateId);
  if (!activeTemplate) {
    mergeFieldsBarElement.classList.add("hidden");
    listElement.innerHTML = "";
    if (extraGroupElement) extraGroupElement.classList.add("hidden");
    if (extraFieldsListElement) extraFieldsListElement.innerHTML = "";
    return;
  }

  let placeholders = activeTemplate.placeholders;
  let hyperlinkFlags = activeTemplate.hyperlinkFlags;
  if (!Array.isArray(placeholders) || !hyperlinkFlags) {
    try {
      const cache = await getOrCreateTemplateCache(activeTemplate);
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
    if (state.preview.templateId !== activeTemplate.id) return;
  }

  mergeFieldsBarElement.classList.remove("hidden");

  const hasAnyLinkPlaceholder = Boolean(
    hyperlinkFlags.hasFriendlyUrlLink || hyperlinkFlags.hasDriveFolderLink
  );

  if (placeholders.length === 0 && !hasAnyLinkPlaceholder) {
    listElement.innerHTML =
      `<span class="merge-bar-empty">No <code>{{...}}</code> text placeholders in this template</span>`;
    renderExtraEditorFieldsForActiveTemplate({ matched: [], unmatched: [] });
    return;
  }

  const hasExcel = state.schools.length > 0 || state.excelColumns.length > 0;
  if (!hasExcel) {
    const neutralPills = placeholders.map(
      (placeholderToken) =>
        `<span class="merge-pill merge-pill-neutral"><code>${escapeHtml(placeholderToken)}</code></span>`
    );
    for (const spec of STUDIO_HYPERLINK_PILL_SPECS) {
      if (hyperlinkFlags[spec.flagKey]) {
        neutralPills.push(
          `<span class="merge-pill merge-pill-neutral" title="Hyperlink placeholder: ${escapeHtml(spec.placeholderUrl)}"><code>${escapeHtml(spec.label)}</code></span>`
        );
      }
    }
    listElement.innerHTML = `${neutralPills.join("")}<span class="merge-bar-empty">Load Excel to match</span>`;
    renderExtraEditorFieldsForActiveTemplate({ matched: [], unmatched: [] });
    return;
  }

  const row = getActivePreviewSchool();
  const analysis = analyzeTemplateMergeFields(
    placeholders,
    row,
    state.excelColumns,
    state.excelDateColumns
  );

  const pills = [];
  for (const matchedField of analysis.matched) {
    pills.push(
      `<span class="merge-pill merge-pill-matched" title="Matched to Excel column: ${escapeHtml(matchedField.col)}">✓ <code>${escapeHtml(matchedField.token)}</code></span>`
    );
  }
  for (const unmatchedField of analysis.unmatched) {
    pills.push(
      `<span class="merge-pill merge-pill-unmatched" title="No matching Excel column found — left untouched in output">⚠ <code>${escapeHtml(unmatchedField.token)}</code> (no Excel match)</span>`
    );
  }
  for (const spec of STUDIO_HYPERLINK_PILL_SPECS) {
    if (!hyperlinkFlags[spec.flagKey]) continue;
    const hasResolvedTarget = Boolean(row && normalizeHttpUrl(row[spec.col]));
    pills.push(
      hasResolvedTarget
        ? `<span class="merge-pill merge-pill-matched" title="Hyperlink ${escapeHtml(spec.placeholderUrl)} will point to ${escapeHtml(spec.col)}">✓ <code>${escapeHtml(spec.label)}</code></span>`
        : `<span class="merge-pill merge-pill-unmatched" title="${escapeHtml(spec.col)} is blank for this school — ${escapeHtml(spec.placeholderUrl)} left unchanged">⚠ <code>${escapeHtml(spec.label)}</code> (blank)</span>`
    );
  }
  listElement.innerHTML = pills.join("");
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
  const activeTemplate = state.templates.get(state.preview.templateId);
  const { docPane, fontStyleEl, styleEl, renderEl } = getPreviewStageContainers();

  if (!activeTemplate || typeof window.docx === "undefined") return;

  const renderSequence = ++state.preview.renderSeq;
  const sameTemplate = state.preview.lastRenderedTemplateId === activeTemplate.id;
  const savedScrollTop = sameTemplate ? docPane.scrollTop : 0;

  setSyncStatus("rendering", "Rendering Word preview...");

  try {
    const row = getActivePreviewSchool();
    let docBytes;
    if (row) {
      const mergeInfo = buildReplacements(row, state.excelDateColumns);
      const cachedTemplate = await getOrCreateTemplateCache(activeTemplate);
      docBytes = await generateMergedDocx(activeTemplate.buf, mergeInfo, {
        previewFast: true,
        cachedTemplate,
      });
    } else {
      docBytes = activeTemplate.buf;
    }

    if (renderSequence !== state.preview.renderSeq) return;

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

    if (renderSequence !== state.preview.renderSeq) {
      // Discard stale render's blob URLs immediately
      collectBlobUrlsFromContainers(stagingBody, stagingStyle).forEach((blobUrl) => {
        try {
          URL.revokeObjectURL(blobUrl);
        } catch (_) {}
      });
      return;
    }

    // Enhance hyperlinks inside rendered preview so they open safely in a new tab
    stagingBody.querySelectorAll("a[href]").forEach((anchorElement) => {
      const href = (anchorElement.getAttribute("href") || "").trim();
      if (!isSafePreviewHref(href)) {
        anchorElement.removeAttribute("href");
        anchorElement.removeAttribute("target");
        anchorElement.removeAttribute("title");
        return;
      }
      anchorElement.setAttribute("target", "_blank");
      anchorElement.setAttribute("rel", "noopener noreferrer");
      anchorElement.setAttribute("title", `Opens: ${href}`);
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
    state.preview.lastRenderedTemplateId = activeTemplate.id;

    docPane.scrollTop = savedScrollTop;
    setSyncStatus("ok", row ? "Live merged preview up to date" : "Showing raw template");
  } catch (err) {
    if (renderSequence !== state.preview.renderSeq) return;
    console.error("Live preview render failed:", err);
    setSyncStatus("error", `Preview error: ${err.message || err}`);
  }
}

function handleInlineEditorInput(inputElement) {
  const row = getActivePreviewSchool();
  if (!row) return;

  const columnName = inputElement.getAttribute("data-col");
  const isDate = inputElement.getAttribute("data-kind") === "date";
  const rawValue = inputElement.value;

  if (isDate) {
    const originalIsoDate = toIsoDateInputValue(row._original[columnName]);
    const nextIsoDate = rawValue.trim();
    if (nextIsoDate === originalIsoDate) {
      row[columnName] = row._original[columnName];
      row._modifiedCols.delete(columnName);
    } else {
      row[columnName] = nextIsoDate || null;
      row._modifiedCols.add(columnName);
    }
  } else {
    const originalText = cleanStr(row._original[columnName]);
    const nextText = cleanStr(rawValue);
    if (nextText === originalText) {
      row[columnName] = row._original[columnName];
      row._modifiedCols.delete(columnName);
    } else {
      row[columnName] = rawValue;
      row._modifiedCols.add(columnName);
    }
  }

  clearGeneratedOutputs();
  inputElement
    .closest(".editor-field")
    ?.classList.toggle("is-modified", row._modifiedCols.has(columnName));
  updateEditorModifiedSummary(row);
  refreshSingleSchoolTableRow(state.preview.schoolIdx);
  updateActiveSchoolDropdownLabel(state.preview.schoolIdx);
  updateStudioPathBar();
  scheduleLivePreviewRender(130);
  if (typeof state.hooks.onSchoolMutated === "function") {
    state.hooks.onSchoolMutated();
  }
}

function resetActiveSchoolOverrides() {
  const row = getActivePreviewSchool();
  if (!row || !row._original) return;

  for (const columnName of Array.from(row._modifiedCols)) {
    row[columnName] = row._original[columnName];
  }
  row._modifiedCols.clear();

  clearGeneratedOutputs();
  populateEditorInputsForActiveSchool();
  refreshSingleSchoolTableRow(state.preview.schoolIdx);
  updateActiveSchoolDropdownLabel(state.preview.schoolIdx);
  updateStudioPathBar();
  renderLivePreviewNow();
  if (typeof state.hooks.onSchoolMutated === "function") {
    state.hooks.onSchoolMutated();
  }
}

function openStudioForSchoolAndTemplate(schoolIndex, templateId = null) {
  if (
    typeof schoolIndex === "number" &&
    schoolIndex >= 0 &&
    schoolIndex < state.schools.length &&
    state.schools[schoolIndex]?._selected
  ) {
    state.preview.schoolIdx = schoolIndex;
  }
  if (templateId && state.templates.has(templateId)) {
    state.preview.templateId = templateId;
  }
  syncLiveStudioControls({ reloadEditor: true, triggerRender: true });
  document.getElementById("liveStudioSection").scrollIntoView({ behavior: "smooth", block: "start" });
}
