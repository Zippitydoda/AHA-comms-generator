/* KHC Communication Merge Studio — Application Entrypoint & Event Wiring */

function wireDropzone(dropzoneElement, onDropEntries, errorStatusId = "excelStatus") {
  ["dragenter", "dragover"].forEach((eventName) => {
    dropzoneElement.addEventListener(eventName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzoneElement.classList.add("drag-over");
    });
  });

  ["dragleave", "drop"].forEach((eventName) => {
    dropzoneElement.addEventListener(eventName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzoneElement.classList.remove("drag-over");
    });
  });

  dropzoneElement.addEventListener("drop", async (e) => {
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
  const currentIndex = allTemplates.findIndex(
    (templateRecord) => templateRecord.id === state.preview.templateId
  );
  const nextIndex = (currentIndex + delta + allTemplates.length) % allTemplates.length;
  state.preview.templateId = allTemplates[nextIndex].id;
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

  const cspMetaElement = document.createElement("meta");
  cspMetaElement.httpEquiv = "Content-Security-Policy";
  cspMetaElement.content =
    `default-src 'none'; script-src 'none'; style-src 'self' file: 'unsafe-inline'; img-src 'self' file: blob: data:; font-src 'self' file: blob: data:; connect-src ${connectSrc}; object-src 'none'; form-action 'none';`;
  document.head.appendChild(cspMetaElement);
}

function wireUploadInputs() {
  wireFileInput("projectFolderInput", "load project folder", (files) =>
    ingestFilesList(mapFileListEntries(files, true))
  );
  wireFileInput("zipBundleInput", "read .zip archive", async (files) => {
    const selectedFile = files && files[0];
    if (selectedFile) await ingestZipArchive(selectedFile, { syncStudio: true });
  });
  wireFileInput("excelInput", "read Excel file", async (files) => {
    const selectedFile = files && files[0];
    if (selectedFile) parseExcelBuffer(await selectedFile.arrayBuffer(), selectedFile.name);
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

  const loadDefaultTemplatesButton = document.getElementById("loadDefaultTemplatesBtn");
  if (loadDefaultTemplatesButton) {
    loadDefaultTemplatesButton.addEventListener("click", async () => {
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
      const templateEntries = entries.filter((entry) => /\.(docx|zip)$/i.test(entry.file.name));
      if (templateEntries.length === 0) {
        showUploadError("Please drop Word (.docx) templates or a .zip here.", "templateStatus");
        return;
      }
      state.defaults.templatesLoadedByUser = true;
      await ingestFilesList(templateEntries);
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
  for (const [elementId, groupKey] of groupCheckboxBindings) {
    document.getElementById(elementId).addEventListener("change", (e) => {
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
  const tableBodyElement = document.getElementById("schoolsTableBody");
  tableBodyElement.addEventListener("click", (e) => {
    const previewButton = e.target.closest(".open-school-preview-btn");
    if (previewButton) {
      openStudioForSchoolAndTemplate(Number(previewButton.dataset.idx), null);
      renderSchoolPicker();
      return;
    }

    const removeButton = e.target.closest(".remove-school-row-btn");
    if (removeButton) {
      removeSchoolFromBatch(Number(removeButton.dataset.idx));
    }
  });
}

function wireLiveStudioEvents() {
  document.getElementById("previewSchoolSelect").addEventListener("change", (e) => {
    const schoolIndex = Number(e.target.value);
    if (!Number.isNaN(schoolIndex) && state.schools[schoolIndex] && state.schools[schoolIndex]._selected) {
      state.preview.schoolIdx = schoolIndex;
      syncLiveStudioControls({ reloadEditor: true, triggerRender: true });
      renderSchoolPicker();
    }
  });

  document.getElementById("previewTemplateSelect").addEventListener("change", (e) => {
    const templateId = e.target.value;
    if (state.templates.has(templateId)) {
      state.preview.templateId = templateId;
      syncLiveStudioControls({ reloadEditor: false, triggerRender: true });
    }
  });

  document.getElementById("prevTemplateBtn").addEventListener("click", () => stepPreviewTemplate(-1));
  document.getElementById("nextTemplateBtn").addEventListener("click", () => stepPreviewTemplate(1));

  document.getElementById("toggleEditorPaneBtn").addEventListener("click", (e) => {
    state.preview.editorOpen = !state.preview.editorOpen;
    document.getElementById("studioWorkspace").classList.toggle("editor-collapsed", !state.preview.editorOpen);
    e.currentTarget.textContent = state.preview.editorOpen ? "Hide Field Editor" : "Show Field Editor";
    e.currentTarget.setAttribute("aria-pressed", String(state.preview.editorOpen));
  });

  document.getElementById("fitDocWidthBtn").addEventListener("click", (e) => {
    state.preview.fitWidth = !state.preview.fitWidth;
    const { renderEl } = getPreviewStageContainers();
    if (renderEl) renderEl.classList.toggle("fit-width", state.preview.fitWidth);
    e.currentTarget.classList.toggle("active-toggle", state.preview.fitWidth);
    e.currentTarget.setAttribute("aria-pressed", String(state.preview.fitWidth));
  });

  document.getElementById("downloadSinglePreviewBtn").addEventListener("click", downloadCurrentPreviewDocx);
  document.getElementById("downloadSinglePreviewPdfBtn").addEventListener("click", downloadCurrentPreviewPdf);

  document.getElementById("outputFormatGroup").addEventListener("click", (e) => {
    const pill = e.target.closest(".format-pill[data-format]");
    if (!pill) return;
    const selectedFormat = pill.getAttribute("data-format");
    if (selectedFormat !== "docx" && selectedFormat !== "pdf" && selectedFormat !== "both") return;
    state.outputFormat = selectedFormat;
    document.querySelectorAll("#outputFormatGroup .format-pill").forEach((pillButton) => {
      const isSelected = pillButton.getAttribute("data-format") === selectedFormat;
      pillButton.classList.toggle("active", isSelected);
      pillButton.setAttribute("aria-pressed", String(isSelected));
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
    const previewButton = e.target.closest(".preview-generated-docx");
    if (previewButton) {
      const school = state.generatedSchools[Number(previewButton.dataset.sidx)];
      const generatedFile = school?.files[Number(previewButton.dataset.fidx)];
      if (school && generatedFile) {
        if (generatedFile.ext === "pdf") {
          const pdfUrl = URL.createObjectURL(new Blob([generatedFile.bytes], { type: PDF_MIME }));
          window.open(pdfUrl, "_blank", "noopener,noreferrer");
          setTimeout(() => URL.revokeObjectURL(pdfUrl), 60000);
        } else {
          openStudioForSchoolAndTemplate(school.schoolIdx, generatedFile.templateId);
        }
      }
      return;
    }

    const downloadButton = e.target.closest(".download-single-docx");
    if (downloadButton) {
      const generatedFile = state.generatedSchools[Number(downloadButton.dataset.sidx)]?.files[
        Number(downloadButton.dataset.fidx)
      ];
      if (generatedFile) {
        triggerBlobDownload(
          new Blob([generatedFile.bytes], { type: generatedFile.mime || DOCX_MIME }),
          generatedFile.name
        );
      }
      return;
    }

    const schoolZipButton = e.target.closest(".download-school-zip");
    if (schoolZipButton) {
      const school = state.generatedSchools[Number(schoolZipButton.dataset.sidx)];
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

  state.hooks.onSchoolMutated = () => {
    renderSchoolPicker();
    scheduleOutlookQueueRebuild();
  };
  renderTemplateChecklists();
  renderSchoolPicker();
  syncDefaultActionButtons();

  wireUploadInputs();
  wireTemplateGroupControls();
  wireSchoolPickerEvents();
  wireSchoolsTableEvents();
  wireLiveStudioEvents();
  wireOutputListEvents();
  wireOutlookQueueEvents();

  loadDefaultUploads();
}

document.addEventListener("DOMContentLoaded", initApp);
