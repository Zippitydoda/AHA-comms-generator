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
    Array.from(schoolSelect.options || []).find((o) => Number(o.value) === idx) ||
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
    .map((idx) => {
      const row = state.schools[idx];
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
  const row = getActivePreviewSchool();
  const hasActiveSchool = Boolean(row);
  const noticeEl = document.getElementById("editorNoSchoolNotice");
  const fieldsContainer = document.getElementById("editorFieldsContainer");
  const modBadge = document.getElementById("editorModifiedBadge");
  const resetBtn = document.getElementById("resetSchoolBtn");

  noticeEl.classList.toggle("hidden", hasActiveSchool);
  fieldsContainer.classList.toggle("editor-disabled", !hasActiveSchool);

  const inputs = fieldsContainer.querySelectorAll("[data-col]");
  if (!hasActiveSchool) {
    noticeEl.innerHTML =
      state.schools.length > 0
        ? `Previewing unmerged template. Search and add a <strong>school above</strong> to merge and edit fields live.`
        : `Previewing unmerged template. Load your <strong>KHC tracker spreadsheet (<code>.xlsx</code>)</strong> to edit school fields live.`;
    populateEditorInputsList(inputs, null);
    modBadge.classList.add("hidden");
    resetBtn.classList.add("hidden");
    return;
  }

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

  const row = getActivePreviewSchool();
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
  const row = getActivePreviewSchool();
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
    for (const spec of STUDIO_HYPERLINK_PILL_SPECS) {
      if (hyperlinkFlags[spec.flagKey]) {
        neutralPills.push(
          `<span class="merge-pill merge-pill-neutral" title="Hyperlink placeholder: ${escapeHtml(spec.placeholderUrl)}"><code>${escapeHtml(spec.label)}</code></span>`
        );
      }
    }
    listEl.innerHTML = `${neutralPills.join("")}<span class="merge-bar-empty">Load Excel to match</span>`;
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
  for (const spec of STUDIO_HYPERLINK_PILL_SPECS) {
    if (!hyperlinkFlags[spec.flagKey]) continue;
    const hasResolvedTarget = Boolean(row && normalizeHttpUrl(row[spec.col]));
    pills.push(
      hasResolvedTarget
        ? `<span class="merge-pill merge-pill-matched" title="Hyperlink ${escapeHtml(spec.placeholderUrl)} will point to ${escapeHtml(spec.col)}">✓ <code>${escapeHtml(spec.label)}</code></span>`
        : `<span class="merge-pill merge-pill-unmatched" title="${escapeHtml(spec.col)} is blank for this school — ${escapeHtml(spec.placeholderUrl)} left unchanged">⚠ <code>${escapeHtml(spec.label)}</code> (blank)</span>`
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
    const row = getActivePreviewSchool();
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
  const row = getActivePreviewSchool();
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
  if (typeof state.hooks.onSchoolMutated === "function") {
    state.hooks.onSchoolMutated();
  }
}

function resetActiveSchoolOverrides() {
  const row = getActivePreviewSchool();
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
  if (typeof state.hooks.onSchoolMutated === "function") {
    state.hooks.onSchoolMutated();
  }
}

function openStudioForSchoolAndTemplate(schoolIdx, templateId = null) {
  if (
    typeof schoolIdx === "number" &&
    schoolIdx >= 0 &&
    schoolIdx < state.schools.length &&
    state.schools[schoolIdx]?._selected
  ) {
    state.preview.schoolIdx = schoolIdx;
  }
  if (templateId && state.templates.has(templateId)) {
    state.preview.templateId = templateId;
  }
  syncLiveStudioControls({ reloadEditor: true, triggerRender: true });
  document.getElementById("liveStudioSection").scrollIntoView({ behavior: "smooth", block: "start" });
}
