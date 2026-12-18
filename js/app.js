/* KHC Communication Merge Studio — Application Entrypoint & Event Wiring */

function wireDropzone(el, onDropEntries, errorStatusId = "excelStatus") {
  ["dragenter", "dragover"].forEach((evtName) => {
    el.addEventListener(evtName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      el.classList.add("drag-over");
    });
  });

  ["dragleave", "drop"].forEach((evtName) => {
    el.addEventListener(evtName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      el.classList.remove("drag-over");
    });
  });

  el.addEventListener("drop", async (e) => {
    try {
      const entries = await readDroppedItems(e.dataTransfer);
      await onDropEntries(entries);
    } catch (err) {
      console.error("Drop ingestion failed:", err);
      showUploadError(`Could not load dropped files: ${err.message || err}`, errorStatusId);
    }
  });
}

function stepPreviewTemplate(delta) {
  const allTemplates = getOrderedTemplates({ includeDisabledGroups: true });
  if (allTemplates.length <= 1) return;
  const curIdx = allTemplates.findIndex((t) => t.id === state.preview.templateId);
  const nextIdx = (curIdx + delta + allTemplates.length) % allTemplates.length;
  state.preview.templateId = allTemplates[nextIdx].id;
  syncLiveStudioControls({ reloadEditor: false, triggerRender: true });
}

function mapFileListEntries(fileList, useRelativePath = true) {
  return Array.from(fileList || []).map((file) => ({
    file,
    path: useRelativePath ? file.webkitRelativePath || file.name : file.name,
  }));
}

function wireFileInput(inputId, errorContext, handler, errorStatusId = "excelStatus") {
  document.getElementById(inputId).addEventListener("change", async (e) => {
    try {
      await handler(e.target.files);
    } catch (err) {
      console.error(`${errorContext} failed:`, err);
      showUploadError(`Could not ${errorContext}: ${err.message || err}`, errorStatusId);
    } finally {
      e.target.value = "";
    }
  });
}

function installRuntimeCsp() {
  if (
    !document.head ||
    typeof document.head.appendChild !== "function" ||
    (typeof document.querySelector === "function" &&
      document.querySelector('meta[http-equiv="Content-Security-Policy"]'))
  ) {
    return;
  }
  const protocol =
    typeof window !== "undefined" && window.location ? window.location.protocol : "";
  const isHttpOrigin = protocol === "http:" || protocol === "https:";
  const connectSrc = isHttpOrigin ? "'self'" : "'none'";

  const csp = document.createElement("meta");
  csp.httpEquiv = "Content-Security-Policy";
  csp.content =
    `default-src 'none'; script-src 'none'; style-src 'self' file: 'unsafe-inline'; img-src 'self' file: blob: data:; font-src 'self' file: blob: data:; connect-src ${connectSrc}; object-src 'none'; form-action 'none';`;
  document.head.appendChild(csp);
}

function wireUploadInputs() {
  wireFileInput("projectFolderInput", "load project folder", (files) =>
    ingestFilesList(mapFileListEntries(files, true))
  );
  wireFileInput("zipBundleInput", "read .zip archive", async (files) => {
    const f = files && files[0];
    if (f) await ingestZipArchive(f, { syncStudio: true });
  });
  wireFileInput("excelInput", "read Excel file", async (files) => {
    const f = files && files[0];
    if (f) parseExcelBuffer(await f.arrayBuffer(), f.name);
  });
  wireFileInput(
    "templatesInput",
    "load Word templates",
    (files) => {
      if (files && files.length > 0) state.defaults.templatesLoadedByUser = true;
      return ingestFilesList(mapFileListEntries(files, false), null);
    },
    "templateStatus"
  );
  wireFileInput(
    "templatesFolderInput",
    "load Templates folder",
    (files) => {
      if (files && files.length > 0) state.defaults.templatesLoadedByUser = true;
      return ingestFilesList(mapFileListEntries(files, true), "school");
    },
    "templateStatus"
  );
  wireFileInput(
    "secretaryFolderInput",
    "load Secretary folder",
    (files) => {
      if (files && files.length > 0) state.defaults.templatesLoadedByUser = true;
      return ingestFilesList(mapFileListEntries(files, true), "secretary");
    },
    "templateStatus"
  );

  const loadDefaultTemplatesBtn = document.getElementById("loadDefaultTemplatesBtn");
  if (loadDefaultTemplatesBtn) {
    loadDefaultTemplatesBtn.addEventListener("click", async () => {
      try {
        await loadDefaultTemplates({ force: true, syncStudio: true });
      } catch (err) {
        showUploadError(`Could not load default templates: ${err.message || err}`, "templateStatus");
      }
    });
  }

  wireDropzone(document.getElementById("bundleDropzone"), (entries) => ingestFilesList(entries));
  wireDropzone(
    document.getElementById("excelDropzone"),
    async (entries) => {
      const excelEntries = entries.filter((entry) => /\.(xlsx|xls)$/i.test(entry.file.name));
      if (excelEntries.length === 0) {
        showUploadError("Please drop an Excel (.xlsx or .xls) file here.", "excelStatus");
        return;
      }
      await ingestFilesList(excelEntries);
    },
    "excelStatus"
  );
  wireDropzone(
    document.getElementById("templatesDropzone"),
    async (entries) => {
      const tmplEntries = entries.filter((entry) => /\.(docx|zip)$/i.test(entry.file.name));
      if (tmplEntries.length === 0) {
        showUploadError("Please drop Word (.docx) templates or a .zip here.", "templateStatus");
        return;
      }
      state.defaults.templatesLoadedByUser = true;
      await ingestFilesList(tmplEntries);
    },
    "templateStatus"
  );
}

function wireTemplateGroupControls() {
  const groupCheckboxBindings = [
    ["includeSchoolTemplates", "school"],
    ["includeSecretaryTemplates", "secretary"],
    ["includeExtraTemplates", "extra"],
  ];
  for (const [elId, groupKey] of groupCheckboxBindings) {
    document.getElementById(elId).addEventListener("change", (e) => {
      state.groupToggles[groupKey] = e.target.checked;
      clearGeneratedOutputs();
      renderTemplateChecklists();
      updateGenerateButtonState();
    });
  }

  const stack = document.querySelector(".template-groups-stack");
  stack.addEventListener("click", (e) => {
    const chip = e.target.closest(".template-item[data-template-id]");
    if (chip) openStudioForSchoolAndTemplate(state.preview.schoolIdx, chip.getAttribute("data-template-id"));
  });
  stack.addEventListener("keydown", (e) => {
    if (e.key !== "Enter" && e.key !== " ") return;
    const chip = e.target.closest(".template-item[data-template-id]");
    if (!chip) return;
    e.preventDefault();
    openStudioForSchoolAndTemplate(state.preview.schoolIdx, chip.getAttribute("data-template-id"));
  });

  document.getElementById("clearTemplatesBtn").addEventListener("click", () => {
    state.defaults.templatesLoadedByUser = true;
    state.defaults.templatesAreDefault = false;
    clearTemplatesState({ revokeBlobs: true });
    clearUploadStatus("templateStatus");
    syncUiAfterDataChange({
      reloadEditor: false,
      triggerRender: false,
      resetQueueOverrides: true,
    });
  });
}

function wireSchoolsTableEvents() {
  document.getElementById("selectAllSchools").addEventListener("change", (e) => {
    const checked = e.target.checked;
    state.schools.forEach((s) => {
      s._selected = checked;
    });
    document.querySelectorAll(".school-row-check").forEach((cb) => {
      cb.checked = checked;
    });
    clearGeneratedOutputs();
    syncSelectedSchoolsCount();
    scheduleOutlookQueueRebuild(60);
  });

  const tbody = document.getElementById("schoolsTableBody");
  tbody.addEventListener("change", (e) => {
    if (!e.target.classList.contains("school-row-check")) return;
    const idx = Number(e.target.dataset.idx);
    if (!state.schools[idx]) return;
    state.schools[idx]._selected = e.target.checked;
    clearGeneratedOutputs();
    syncSelectedSchoolsCount();
    scheduleOutlookQueueRebuild(60);
  });

  tbody.addEventListener("click", (e) => {
    const previewBtn = e.target.closest(".open-school-preview-btn");
    if (!previewBtn) return;
    openStudioForSchoolAndTemplate(Number(previewBtn.dataset.idx), null);
  });
}

function wireLiveStudioEvents() {
  document.getElementById("previewSchoolSelect").addEventListener("change", (e) => {
    const idx = Number(e.target.value);
    if (!Number.isNaN(idx) && state.schools[idx]) {
      state.preview.schoolIdx = idx;
      syncLiveStudioControls({ reloadEditor: true, triggerRender: true });
    }
  });

  document.getElementById("previewTemplateSelect").addEventListener("change", (e) => {
    const tid = e.target.value;
    if (state.templates.has(tid)) {
      state.preview.templateId = tid;
      syncLiveStudioControls({ reloadEditor: false, triggerRender: true });
    }
  });

  document.getElementById("prevTemplateBtn").addEventListener("click", () => stepPreviewTemplate(-1));
  document.getElementById("nextTemplateBtn").addEventListener("click", () => stepPreviewTemplate(1));

  document.getElementById("toggleEditorPaneBtn").addEventListener("click", (e) => {
    state.preview.editorOpen = !state.preview.editorOpen;
    document.getElementById("studioWorkspace").classList.toggle("editor-collapsed", !state.preview.editorOpen);
    e.currentTarget.textContent = state.preview.editorOpen ? "Hide Field Editor" : "Show Field Editor";
  });

  document.getElementById("fitDocWidthBtn").addEventListener("click", (e) => {
    state.preview.fitWidth = !state.preview.fitWidth;
    const { renderEl } = getPreviewStageContainers();
    if (renderEl) renderEl.classList.toggle("fit-width", state.preview.fitWidth);
    e.currentTarget.classList.toggle("active-toggle", state.preview.fitWidth);
  });

  document.getElementById("downloadSinglePreviewBtn").addEventListener("click", downloadCurrentPreviewDocx);
  document.getElementById("downloadSinglePreviewPdfBtn").addEventListener("click", downloadCurrentPreviewPdf);

  document.getElementById("outputFormatGroup").addEventListener("click", (e) => {
    const pill = e.target.closest(".format-pill[data-format]");
    if (!pill) return;
    const fmt = pill.getAttribute("data-format");
    if (fmt !== "docx" && fmt !== "pdf" && fmt !== "both") return;
    state.outputFormat = fmt;
    document.querySelectorAll("#outputFormatGroup .format-pill").forEach((btn) => {
      btn.classList.toggle("active", btn.getAttribute("data-format") === fmt);
    });
    clearGeneratedOutputs();
    updateGenerateButtonState();
    updateStudioPathBar();
  });

  document.getElementById("editorFieldsContainer").addEventListener("input", (e) => {
    if (e.target && e.target.hasAttribute("data-col")) {
      handleInlineEditorInput(e.target);
    }
  });

  document.getElementById("resetSchoolBtn").addEventListener("click", resetActiveSchoolOverrides);
  document.getElementById("generateBtn").addEventListener("click", runGeneration);
}

function wireOutputListEvents() {
  document.getElementById("downloadAllZipBtn").addEventListener("click", () => {
    if (state.allZipBlob) {
      triggerBlobDownload(state.allZipBlob, "KHC_Communications_Output.zip");
    }
  });
  document.getElementById("saveToFolderBtn").addEventListener("click", saveDirectlyToFolder);

  document.getElementById("outputSchoolsList").addEventListener("click", async (e) => {
    const previewGenBtn = e.target.closest(".preview-generated-docx");
    if (previewGenBtn) {
      const school = state.generatedSchools[Number(previewGenBtn.dataset.sidx)];
      const fileObj = school?.files[Number(previewGenBtn.dataset.fidx)];
      if (school && fileObj) {
        if (fileObj.ext === "pdf") {
          const pdfUrl = URL.createObjectURL(new Blob([fileObj.bytes], { type: PDF_MIME }));
          window.open(pdfUrl, "_blank", "noopener,noreferrer");
          setTimeout(() => URL.revokeObjectURL(pdfUrl), 60000);
        } else {
          openStudioForSchoolAndTemplate(school.schoolIdx, fileObj.templateId);
        }
      }
      return;
    }

    const singleBtn = e.target.closest(".download-single-docx");
    if (singleBtn) {
      const fileObj = state.generatedSchools[Number(singleBtn.dataset.sidx)]?.files[
        Number(singleBtn.dataset.fidx)
      ];
      if (fileObj) {
        triggerBlobDownload(new Blob([fileObj.bytes], { type: fileObj.mime || DOCX_MIME }), fileObj.name);
      }
      return;
    }

    const schoolZipBtn = e.target.closest(".download-school-zip");
    if (schoolZipBtn) {
      const school = state.generatedSchools[Number(schoolZipBtn.dataset.sidx)];
      if (school) {
        triggerBlobDownload(await buildSchoolZipBlob(school), `${school.folderName}.zip`);
      }
    }
  });
}

async function initApp() {
  try {
    await ensureFileProtocolDefaultBundle();
  } finally {
    installRuntimeCsp();
  }

  if (
    typeof window.XLSX === "undefined" ||
    typeof window.JSZip === "undefined" ||
    typeof window.docx === "undefined"
  ) {
    showUploadError(
      "Required libraries (SheetJS / JSZip / docx-preview) could not be loaded from vendor/. Verify vendor/*.min.js files are present.",
      "excelStatus"
    );
    return;
  }

  state.hooks.onSchoolMutated = () => scheduleOutlookQueueRebuild();
  renderTemplateChecklists();
  syncDefaultActionButtons();

  wireUploadInputs();
  wireTemplateGroupControls();
  wireSchoolsTableEvents();
  wireLiveStudioEvents();
  wireOutputListEvents();
  wireOutlookQueueEvents();

  loadDefaultUploads();
}

document.addEventListener("DOMContentLoaded", initApp);
