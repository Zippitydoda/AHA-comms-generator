/* KHC Communication Merge Studio — File/ZIP Ingestion, Batch Generation & Event Wiring */

// ---------------- File & Workbook Ingestion ----------------

function parseExcelBuffer(
  buffer,
  fileName,
  { syncStudio = true, isDefault = false } = {}
) {
  const { selectedSheetName, orderedHeaders, detectedDateCols, normalizedRows } =
    parseExcelWorkbook(buffer);

  clearGeneratedOutputs();
  state.excelColumns = orderedHeaders;
  state.excelDateColumns = detectedDateCols;
  state.defaults.excelIsDefault = isDefault;
  if (state.outlookQueue && state.outlookQueue.userOverrides) {
    state.outlookQueue.userOverrides.clear();
  }

  // Filter out empty / blank School Name rows and snapshot original values for reset
  const validSchools = normalizedRows
    .filter((r) => !isMissing(r["School Name"]) && cleanStr(r["School Name"]) !== "")
    .map((r) => {
      const schoolRow = {
        ...r,
        _selected: true,
        _original: { ...r },
        _modifiedCols: new Set(),
      };
      Object.defineProperty(schoolRow, "_dateCols", {
        value: detectedDateCols,
        enumerable: false,
        writable: true,
        configurable: true,
      });
      return schoolRow;
    });

  // Check missing columns
  const presentCols = new Set(orderedHeaders);
  const missingCols = REQUIRED_EXCEL_COLUMNS.filter((c) => !presentCols.has(c));

  state.schools = validSchools;
  state.preview.schoolIdx = 0;

  renderExcelLoadStatus(fileName, selectedSheetName, validSchools.length, missingCols, {
    isDefault,
  });
  renderSchoolsTable();
  if (typeof syncDefaultActionButtons === "function") {
    syncDefaultActionButtons();
  }
  if (syncStudio) {
    syncLiveStudioControls({ reloadEditor: true, triggerRender: true });
    updateGenerateButtonState();
    if (typeof rebuildOutlookQueue === "function") {
      rebuildOutlookQueue();
    }
  }
}

function shouldIgnorePath(relativePath) {
  const parts = String(relativePath || "").replace(/\\/g, "/").split("/");
  const base = parts[parts.length - 1];
  if (!base || base.startsWith("~$") || base.startsWith(".")) return true;
  // Ignore __MACOSX or existing Output directory if user drops the whole project folder
  return parts.some(
    (seg) => seg.toLowerCase() === "output" || seg === "__MACOSX"
  );
}

function isPreferredExcelFilename(lowerName) {
  return /comms\s*merge|task[\s_-]*tracker|\bcomms\b/i.test(lowerName);
}

function registerTemplateBuffer(
  fileName,
  arrayBuffer,
  relativePath = "",
  forcedCategory = null,
  preloadedCache = null
) {
  clearGeneratedOutputs();
  const category = classifyTemplate(fileName, relativePath, forcedCategory);
  const id = makeTemplateId(category, fileName);
  const dateCol = inferDateColumnForTemplate(fileName);

  state.templates.set(id, {
    id,
    name: fileName,
    buf: arrayBuffer,
    category,
    dateCol,
    placeholders: preloadedCache ? preloadedCache.placeholders : null,
    hyperlinkFlags: preloadedCache ? preloadedCache.hyperlinkFlags : null,
    cachePromise: preloadedCache ? Promise.resolve(preloadedCache) : null,
  });
}

async function validateAndRegisterTemplate(
  fileName,
  arrayBuffer,
  relativePath = "",
  forcedCategory = null
) {
  let cache;
  try {
    cache = await prepareTemplateCache(arrayBuffer);
  } catch (err) {
    throw new Error(`"${fileName}" is not a valid Word (.docx) archive.`);
  }
  const hasDocumentXml = cache.xmlEntries.some(
    (entry) => entry.path.toLowerCase() === "word/document.xml"
  );
  if (!hasDocumentXml) {
    throw new Error(`"${fileName}" is missing word/document.xml.`);
  }
  registerTemplateBuffer(fileName, arrayBuffer, relativePath, forcedCategory, cache);
}

async function ingestFilesList(fileEntries, forcedCategory = null) {
  let excelCandidate = null;
  let loadedDocxCount = 0;

  for (const { file, path } of fileEntries) {
    if (shouldIgnorePath(path)) continue;
    const lower = file.name.toLowerCase();

    if (lower.endsWith(".zip")) {
      await ingestZipArchive(file, { syncStudio: false });
      continue;
    }

    if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) {
      state.defaults.excelLoadedByUser = true;
      if (!excelCandidate || isPreferredExcelFilename(lower)) {
        excelCandidate = file;
      }
    } else if (lower.endsWith(".docx")) {
      state.defaults.templatesLoadedByUser = true;
      const buf = await file.arrayBuffer();
      await validateAndRegisterTemplate(file.name, buf, path, forcedCategory);
      loadedDocxCount++;
    }
  }

  if (loadedDocxCount > 0) {
    state.defaults.templatesLoadedByUser = true;
    state.defaults.templatesAreDefault = false;
    clearUploadStatus("templateStatus");
  }

  let reloadedExcel = false;
  if (excelCandidate) {
    state.defaults.excelLoadedByUser = true;
    state.defaults.excelIsDefault = false;
    const buf = await excelCandidate.arrayBuffer();
    parseExcelBuffer(buf, excelCandidate.name, { syncStudio: false, isDefault: false });
    reloadedExcel = true;
  }

  renderTemplateChecklists();
  if (typeof syncDefaultActionButtons === "function") {
    syncDefaultActionButtons();
  }
  syncLiveStudioControls({ reloadEditor: reloadedExcel, triggerRender: true });
  updateGenerateButtonState();
  if (typeof rebuildOutlookQueue === "function") {
    rebuildOutlookQueue();
  }
}

async function ingestZipArchive(zipFile, { syncStudio = true } = {}) {
  const zip = await JSZip.loadAsync(await zipFile.arrayBuffer());
  let excelEntry = null;
  let loadedDocxCount = 0;

  for (const [rawRelPath, entry] of Object.entries(zip.files)) {
    const relPath = rawRelPath.replace(/\\/g, "/");
    if (entry.dir || shouldIgnorePath(relPath)) continue;
    const baseName = relPath.split("/").pop();
    const lower = baseName.toLowerCase();

    if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) {
      state.defaults.excelLoadedByUser = true;
      if (!excelEntry || isPreferredExcelFilename(lower)) {
        excelEntry = { baseName, entry };
      }
    } else if (lower.endsWith(".docx")) {
      state.defaults.templatesLoadedByUser = true;
      const buf = await entry.async("arraybuffer");
      await validateAndRegisterTemplate(baseName, buf, relPath, null);
      loadedDocxCount++;
    }
  }

  if (loadedDocxCount > 0) {
    state.defaults.templatesLoadedByUser = true;
    state.defaults.templatesAreDefault = false;
    clearUploadStatus("templateStatus");
  }

  let reloadedExcel = false;
  if (excelEntry) {
    state.defaults.excelLoadedByUser = true;
    state.defaults.excelIsDefault = false;
    const buf = await excelEntry.entry.async("arraybuffer");
    parseExcelBuffer(buf, excelEntry.baseName, { syncStudio: false, isDefault: false });
    reloadedExcel = true;
  }

  if (syncStudio) {
    renderTemplateChecklists();
    if (typeof syncDefaultActionButtons === "function") {
      syncDefaultActionButtons();
    }
    syncLiveStudioControls({ reloadEditor: reloadedExcel, triggerRender: true });
    updateGenerateButtonState();
    if (typeof rebuildOutlookQueue === "function") {
      rebuildOutlookQueue();
    }
  }
}

// Traverse dropped folders recursively via webkitGetAsEntry
async function readDroppedItems(dataTransfer) {
  const results = [];
  const items = Array.from(dataTransfer.items || []);

  async function traverseEntry(entry, prefix = "") {
    if (!entry) return;
    if (entry.isFile) {
      const file = await new Promise((res, rej) => entry.file(res, rej));
      results.push({ file, path: prefix + file.name });
    } else if (entry.isDirectory) {
      if (entry.name.toLowerCase() === "output" || entry.name === "__MACOSX") return;
      const reader = entry.createReader();
      let batch = [];
      do {
        batch = await new Promise((res, rej) => reader.readEntries(res, rej));
        for (const child of batch) {
          await traverseEntry(child, `${prefix}${entry.name}/`);
        }
      } while (batch.length > 0);
    }
  }

  if (items.length > 0 && typeof items[0].webkitGetAsEntry === "function") {
    const entries = items.map((it) => it.webkitGetAsEntry()).filter(Boolean);
    for (const entry of entries) {
      await traverseEntry(entry);
    }
  } else {
    for (const file of Array.from(dataTransfer.files || [])) {
      results.push({ file, path: file.webkitRelativePath || file.name });
    }
  }
  return results;
}

// ---------------- Batch Generation & Output Actions ----------------

async function downloadCurrentPreviewDocx() {
  const tmpl = state.templates.get(state.preview.templateId);
  if (!tmpl) return;

  const row = state.schools[state.preview.schoolIdx] || null;
  const mergeInfo = row ? buildReplacements(row, state.excelDateColumns) : null;
  const spec = resolveOutputFileSpec(tmpl, row, mergeInfo);

  const bytes = mergeInfo
    ? await generateMergedDocx(tmpl.buf, mergeInfo, {
        previewFast: false,
        cachedTemplate: await getOrCreateTemplateCache(tmpl),
      })
    : new Uint8Array(tmpl.buf);

  const blob = new Blob([bytes], { type: DOCX_MIME });
  triggerBlobDownload(blob, spec.outputName);
}

async function downloadCurrentPreviewPdf() {
  const tmpl = state.templates.get(state.preview.templateId);
  if (!tmpl) return;

  const pdfBtn = document.getElementById("downloadSinglePreviewPdfBtn");
  const pdfLabel = document.getElementById("downloadSinglePreviewPdfLabel");
  pdfBtn.disabled = true;
  pdfLabel.textContent = "Building PDF...";

  try {
    const row = state.schools[state.preview.schoolIdx] || null;
    const mergeInfo = row ? buildReplacements(row, state.excelDateColumns) : null;
    const spec = resolveOutputFileSpec(tmpl, row, mergeInfo);

    const docxBytes = mergeInfo
      ? await generateMergedDocx(tmpl.buf, mergeInfo, {
          previewFast: true,
          cachedTemplate: await getOrCreateTemplateCache(tmpl),
        })
      : new Uint8Array(tmpl.buf);

    const pdfBytes = await generatePdfFromDocxBytes(docxBytes);
    const blob = new Blob([pdfBytes], { type: PDF_MIME });
    triggerBlobDownload(blob, spec.pdfOutputName);
  } catch (err) {
    console.error("PDF export failed:", err);
    setSyncStatus("error", `PDF export error: ${err.message || err}`);
  } finally {
    pdfBtn.disabled = !state.templates.has(state.preview.templateId);
    pdfLabel.textContent = "Download .pdf";
  }
}

// ---------------- Batch Generation & Output Actions ----------------

async function runGeneration() {
  const selectedEntries = state.schools
    .map((row, schoolIdx) => ({ row, schoolIdx }))
    .filter(({ row }) => row._selected);
  const templates = getOrderedTemplates({ includeDisabledGroups: false });
  if (selectedEntries.length === 0 || templates.length === 0) return;

  const generateBtn = document.getElementById("generateBtn");
  const progressWrap = document.getElementById("progressBarWrap");
  const progressFill = document.getElementById("progressFill");
  const progressText = document.getElementById("progressText");
  const progressCount = document.getElementById("progressCount");
  const outputSection = document.getElementById("outputSection");
  const folderBanner = document.getElementById("folderSaveBanner");

  clearGeneratedOutputs();
  state.isGenerating = true;
  generateBtn.disabled = true;
  folderBanner.classList.add("hidden");
  progressWrap.classList.remove("hidden");
  progressFill.style.width = "0%";

  const includeDocx = state.outputFormat === "docx" || state.outputFormat === "both";
  const includePdf = state.outputFormat === "pdf" || state.outputFormat === "both";
  const stepsPerTemplate = (includeDocx ? 1 : 0) + (includePdf ? 1 : 0);
  const totalTasks = selectedEntries.length * templates.length * stepsPerTemplate;
  let completed = 0;

  const masterZip = new JSZip();
  const generatedSchools = [];
  const usedFoldersLower = new Set();

  function advanceProgress() {
    completed++;
    const pct = Math.round((completed / totalTasks) * 100);
    progressFill.style.width = `${pct}%`;
    progressCount.textContent = `${pct}%`;
  }

  try {
    const templateCache = new Map();
    for (const tmpl of templates) {
      templateCache.set(tmpl.id, await getOrCreateTemplateCache(tmpl));
    }

    for (const { row, schoolIdx } of selectedEntries) {
      const mergeInfo = buildReplacements(row, state.excelDateColumns);
      const uniqueFolderName = allocateUniqueFolderName(mergeInfo.safeSchoolName, usedFoldersLower);
      const schoolFolderZip = masterZip.folder(uniqueFolderName);
      const schoolFiles = [];
      const usedRelPathsLower = new Set();

      for (const tmpl of templates) {
        progressText.textContent = `Merging ${mergeInfo.schoolName} — ${tmpl.name}...`;
        const docxBytes = await generateMergedDocx(tmpl.buf, mergeInfo, {
          previewFast: !includeDocx,
          cachedTemplate: templateCache.get(tmpl.id),
        });
        const spec = resolveOutputFileSpec(tmpl, row, mergeInfo, uniqueFolderName, usedRelPathsLower);
        const targetZipFolder = spec.subfolder
          ? schoolFolderZip.folder(spec.subfolder)
          : schoolFolderZip;

        if (includeDocx) {
          targetZipFolder.file(spec.outputName, docxBytes);
          schoolFiles.push({
            name: spec.outputName,
            ext: "docx",
            mime: DOCX_MIME,
            subfolder: spec.subfolder,
            relPath: spec.relPathInSchool,
            templateId: tmpl.id,
            bytes: docxBytes,
          });
          advanceProgress();
        }

        if (includePdf) {
          progressText.textContent = `Rendering PDF ${mergeInfo.schoolName} — ${spec.pdfOutputName}...`;
          const pdfBytes = await generatePdfFromDocxBytes(docxBytes);
          targetZipFolder.file(spec.pdfOutputName, pdfBytes);
          schoolFiles.push({
            name: spec.pdfOutputName,
            ext: "pdf",
            mime: PDF_MIME,
            subfolder: spec.subfolder,
            relPath: spec.pdfRelPathInSchool,
            templateId: tmpl.id,
            bytes: pdfBytes,
          });
          advanceProgress();
        }
      }

      generatedSchools.push({
        schoolIdx,
        schoolName: mergeInfo.schoolName,
        folderName: uniqueFolderName,
        files: schoolFiles,
      });
    }

    progressText.textContent = "Packaging Output ZIP archive...";
    const allZipBlob = await masterZip.generateAsync({
      type: "blob",
      compression: "DEFLATE",
      compressionOptions: { level: 6 },
    });

    state.generatedSchools = generatedSchools;
    state.allZipBlob = allZipBlob;

    renderOutputSection();
    outputSection.classList.remove("hidden");
    outputSection.scrollIntoView({ behavior: "smooth", block: "start" });
    progressText.textContent = `Completed ${completed} file${completed === 1 ? "" : "s"} across ${generatedSchools.length} school folder${generatedSchools.length === 1 ? "" : "s"}.`;
  } catch (err) {
    console.error(err);
    progressText.textContent = `Error during generation: ${err.message || err}`;
  } finally {
    state.isGenerating = false;
    updateGenerateButtonState();
  }
}

function triggerBlobDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

async function saveDirectlyToFolder() {
  if (typeof window.showDirectoryPicker !== "function") return;
  const banner = document.getElementById("folderSaveBanner");

  try {
    const rootDirHandle = await window.showDirectoryPicker({ mode: "readwrite" });
    let writtenCount = 0;
    const skipped = [];

    for (const school of state.generatedSchools) {
      const schoolDirHandle = await rootDirHandle.getDirectoryHandle(school.folderName, {
        create: true,
      });
      const subDirCache = new Map();

      for (const f of school.files) {
        try {
          let targetDirHandle = schoolDirHandle;
          if (f.subfolder) {
            if (!subDirCache.has(f.subfolder)) {
              const subHandle = await schoolDirHandle.getDirectoryHandle(f.subfolder, {
                create: true,
              });
              subDirCache.set(f.subfolder, subHandle);
            }
            targetDirHandle = subDirCache.get(f.subfolder);
          }

          const fileHandle = await targetDirHandle.getFileHandle(f.name, { create: true });
          const writable = await fileHandle.createWritable();
          await writable.write(f.bytes);
          await writable.close();
          writtenCount++;
        } catch (fileErr) {
          skipped.push(`${school.folderName}/${f.relPath}`);
        }
      }
    }

    banner.classList.remove("hidden", "status-ok", "status-warn");
    if (skipped.length > 0) {
      banner.classList.add("status-warn");
      banner.textContent = `Saved ${writtenCount} files to "${rootDirHandle.name}". Skipped ${skipped.length} locked file(s) (close in Word to overwrite): ${skipped.join(", ")}`;
    } else {
      banner.classList.add("status-ok");
      banner.textContent = `Saved all ${writtenCount} documents (including Secretary Emails subfolders) inside "${rootDirHandle.name}".`;
    }
  } catch (err) {
    if (err && err.name === "AbortError") return;
    banner.classList.remove("hidden", "status-ok");
    banner.classList.add("status-warn");
    banner.textContent = `Could not write to folder: ${err.message || err}`;
  }
}

// ---------------- Event Wiring ----------------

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

async function loadDefaultExcel({ force = false, syncStudio = true } = {}) {
  const manifest = typeof getDefaultManifest === "function" ? getDefaultManifest() : null;
  if (!manifest || !manifest.excel || typeof loadDefaultAssetBuffer !== "function") {
    return false;
  }
  if (!force && state.defaults.excelLoadedByUser) {
    return false;
  }
  if (force) {
    state.defaults.excelLoadedByUser = false;
  }

  state.defaults.loadingExcel = true;
  if (typeof syncDefaultActionButtons === "function") {
    syncDefaultActionButtons();
  }

  const excelNameEl = document.getElementById("excelFileName");
  const excelMetaEl = document.getElementById("excelMeta");
  if (excelNameEl) excelNameEl.textContent = "Loading default spreadsheet...";
  if (excelMetaEl) excelMetaEl.textContent = manifest.excel.name;

  try {
    const buf = await loadDefaultAssetBuffer(manifest.excel);
    if (!force && state.defaults.excelLoadedByUser) {
      return false;
    }
    parseExcelBuffer(buf, manifest.excel.name, { syncStudio, isDefault: true });
    return true;
  } catch (err) {
    if (!state.defaults.excelLoadedByUser && state.schools.length === 0) {
      if (excelNameEl) excelNameEl.textContent = "Click to choose or drag .xlsx file";
      if (excelMetaEl) excelMetaEl.textContent = "Supports .xlsx workbooks";
    }
    throw err;
  } finally {
    state.defaults.loadingExcel = false;
    if (typeof syncDefaultActionButtons === "function") {
      syncDefaultActionButtons();
    }
  }
}

async function loadDefaultTemplates({ force = false, syncStudio = true } = {}) {
  const manifest = typeof getDefaultManifest === "function" ? getDefaultManifest() : null;
  if (
    !manifest ||
    !Array.isArray(manifest.templates) ||
    manifest.templates.length === 0 ||
    typeof loadDefaultAssetBuffer !== "function"
  ) {
    return false;
  }
  if (!force && state.defaults.templatesLoadedByUser) {
    return false;
  }
  if (force) {
    state.defaults.templatesLoadedByUser = false;
    state.templates.clear();
    state.preview.templateId = "";
    state.preview.lastRenderedTemplateId = "";
    clearGeneratedOutputs();
    renderTemplateChecklists();
  }

  state.defaults.loadingTemplates = true;
  if (typeof syncDefaultActionButtons === "function") {
    syncDefaultActionButtons();
  }

  const total = manifest.templates.length;
  let fetchedCount = 0;
  showUploadInfo(`Loading default templates (0 / ${total})...`, "templateStatus");

  try {
    const loadedAssets = [];
    const batchSize = typeof isFileProtocol === "function" && isFileProtocol() ? 1 : 4;

    for (let i = 0; i < manifest.templates.length; i += batchSize) {
      if (!force && state.defaults.templatesLoadedByUser) {
        return false;
      }
      const slice = manifest.templates.slice(i, i + batchSize);
      const buffers = await Promise.all(
        slice.map(async (item) => {
          const buf = await loadDefaultAssetBuffer(item);
          fetchedCount++;
          if (force || !state.defaults.templatesLoadedByUser) {
            showUploadInfo(
              `Loading default templates (${fetchedCount} / ${total})...`,
              "templateStatus"
            );
          }
          return { item, buf };
        })
      );
      loadedAssets.push(...buffers);
    }

    if (!force && state.defaults.templatesLoadedByUser) {
      return false;
    }

    for (const { item, buf } of loadedAssets) {
      if (!force && state.defaults.templatesLoadedByUser) {
        return false;
      }
      await validateAndRegisterTemplate(item.name, buf, item.path, item.category);
    }

    state.defaults.templatesAreDefault = true;
    clearUploadStatus("templateStatus");

    if (syncStudio) {
      renderTemplateChecklists();
      syncLiveStudioControls({ reloadEditor: false, triggerRender: true });
      updateGenerateButtonState();
      if (typeof rebuildOutlookQueue === "function") {
        rebuildOutlookQueue();
      }
    }
    return true;
  } catch (err) {
    if (!state.defaults.templatesLoadedByUser && state.templates.size === 0) {
      clearUploadStatus("templateStatus");
    }
    throw err;
  } finally {
    state.defaults.loadingTemplates = false;
    if (typeof syncDefaultActionButtons === "function") {
      syncDefaultActionButtons();
    }
  }
}

async function loadDefaultUploads() {
  let loadedExcel = false;
  let loadedTemplates = false;

  try {
    loadedExcel = await loadDefaultExcel({ force: false, syncStudio: false });
  } catch (err) {
    console.warn("Default Excel auto-load skipped:", err);
    if (!state.defaults.excelLoadedByUser && state.schools.length === 0) {
      showUploadInfo(
        `Default spreadsheet not auto-loaded (${err.message || err}). Upload an .xlsx file above.`,
        "excelStatus"
      );
    }
  }

  try {
    loadedTemplates = await loadDefaultTemplates({ force: false, syncStudio: false });
  } catch (err) {
    console.warn("Default templates auto-load skipped:", err);
    if (!state.defaults.templatesLoadedByUser && state.templates.size === 0) {
      showUploadInfo(
        `Default templates not auto-loaded (${err.message || err}). Upload .docx files above.`,
        "templateStatus"
      );
    }
  }

  if (loadedExcel || loadedTemplates) {
    renderTemplateChecklists();
    syncLiveStudioControls({ reloadEditor: loadedExcel, triggerRender: true });
    updateGenerateButtonState();
    if (typeof rebuildOutlookQueue === "function") {
      rebuildOutlookQueue();
    }
  }

  if (typeof syncDefaultActionButtons === "function") {
    syncDefaultActionButtons();
  }
}

async function initApp() {
  try {
    if (typeof ensureFileProtocolDefaultBundle === "function") {
      await ensureFileProtocolDefaultBundle();
    }
  } finally {
    installRuntimeCsp();
  }

  if (
    typeof window.XLSX === "undefined" ||
    typeof window.JSZip === "undefined" ||
    typeof window.docx === "undefined"
  ) {
    const statusEl = document.getElementById("excelStatus");
    statusEl.classList.remove("hidden");
    statusEl.classList.add("status-err");
    statusEl.textContent =
      "Required libraries (SheetJS / JSZip / docx-preview) could not be loaded from vendor/. Verify vendor/*.min.js files are present.";
    return;
  }

  renderTemplateChecklists();
  if (typeof syncDefaultActionButtons === "function") {
    syncDefaultActionButtons();
  }

  // Quick Load, Excel, and Template file/folder inputs
  wireFileInput("projectFolderInput", "load project folder", (files) =>
    ingestFilesList(mapFileListEntries(files, true))
  );
  wireFileInput("zipBundleInput", "read .zip archive", async (files) => {
    const f = files && files[0];
    if (f) await ingestZipArchive(f, { syncStudio: true });
  });
  wireFileInput("excelInput", "read Excel file", async (files) => {
    const f = files && files[0];
    if (f) {
      state.defaults.excelLoadedByUser = true;
      state.defaults.excelIsDefault = false;
      parseExcelBuffer(await f.arrayBuffer(), f.name, { isDefault: false });
    }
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

  const loadDefaultExcelBtn = document.getElementById("loadDefaultExcelBtn");
  if (loadDefaultExcelBtn) {
    loadDefaultExcelBtn.addEventListener("click", async () => {
      try {
        await loadDefaultExcel({ force: true, syncStudio: true });
      } catch (err) {
        showUploadError(`Could not load default spreadsheet: ${err.message || err}`, "excelStatus");
      }
    });
  }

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

  // Template Group Checkboxes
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

  // Click any loaded template chip in Step 2 to preview it immediately
  document.querySelector(".template-groups-stack").addEventListener("click", (e) => {
    const chip = e.target.closest(".template-item[data-template-id]");
    if (!chip) return;
    const tid = chip.getAttribute("data-template-id");
    openStudioForSchoolAndTemplate(state.preview.schoolIdx, tid);
  });

  document.querySelector(".template-groups-stack").addEventListener("keydown", (e) => {
    if (e.key !== "Enter" && e.key !== " ") return;
    const chip = e.target.closest(".template-item[data-template-id]");
    if (!chip) return;
    e.preventDefault();
    openStudioForSchoolAndTemplate(state.preview.schoolIdx, chip.getAttribute("data-template-id"));
  });

  document.getElementById("clearTemplatesBtn").addEventListener("click", () => {
    state.templates.clear();
    state.preview.templateId = "";
    state.preview.lastRenderedTemplateId = "";
    state.defaults.templatesLoadedByUser = true;
    state.defaults.templatesAreDefault = false;
    clearGeneratedOutputs();
    clearUploadStatus("templateStatus");
    revokeActivePreviewBlobs();
    const { renderEl, styleEl, fontStyleEl } = getPreviewStageContainers();
    if (renderEl) renderEl.replaceChildren();
    if (styleEl) styleEl.replaceChildren();
    if (fontStyleEl) fontStyleEl.replaceChildren();
    renderTemplateChecklists();
    if (typeof syncDefaultActionButtons === "function") {
      syncDefaultActionButtons();
    }
    syncLiveStudioControls({ reloadEditor: false, triggerRender: false });
    updateGenerateButtonState();
    if (typeof rebuildOutlookQueue === "function") {
      rebuildOutlookQueue({ resetOverrides: true });
    }
  });

  // Drag-and-drop zones
  wireDropzone(document.getElementById("bundleDropzone"), (entries) => ingestFilesList(entries));
  wireDropzone(
    document.getElementById("excelDropzone"),
    async (entries) => {
      const excelEntries = entries.filter((entry) => /\.(xlsx|xls)$/i.test(entry.file.name));
      if (excelEntries.length === 0) {
        showUploadError("Please drop an Excel (.xlsx or .xls) file here.", "excelStatus");
        return;
      }
      state.defaults.excelLoadedByUser = true;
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

  // School selection checkboxes & Live Preview button in Step 3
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
    if (typeof scheduleOutlookQueueRebuild === "function") {
      scheduleOutlookQueueRebuild(60);
    }
  });

  document.getElementById("schoolsTableBody").addEventListener("change", (e) => {
    if (e.target.classList.contains("school-row-check")) {
      const idx = Number(e.target.dataset.idx);
      if (state.schools[idx]) {
        state.schools[idx]._selected = e.target.checked;
        clearGeneratedOutputs();
        syncSelectedSchoolsCount();
        if (typeof scheduleOutlookQueueRebuild === "function") {
          scheduleOutlookQueueRebuild(60);
        }
      }
    }
  });

  document.getElementById("schoolsTableBody").addEventListener("click", (e) => {
    const previewBtn = e.target.closest(".open-school-preview-btn");
    if (!previewBtn) return;
    const idx = Number(previewBtn.dataset.idx);
    openStudioForSchoolAndTemplate(idx, null);
  });

  // Live Studio Toolbar & Inline Field Overrides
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
    const workspace = document.getElementById("studioWorkspace");
    workspace.classList.toggle("editor-collapsed", !state.preview.editorOpen);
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

  // Output format segmented selector (.docx / .pdf / Both)
  document.getElementById("outputFormatGroup").addEventListener("click", (e) => {
    const pill = e.target.closest(".format-pill[data-format]");
    if (!pill) return;
    const fmt = pill.getAttribute("data-format");
    if (fmt === "docx" || fmt === "pdf" || fmt === "both") {
      state.outputFormat = fmt;
      document.querySelectorAll("#outputFormatGroup .format-pill").forEach((btn) => {
        btn.classList.toggle("active", btn.getAttribute("data-format") === fmt);
      });
      clearGeneratedOutputs();
      updateGenerateButtonState();
      updateStudioPathBar();
    }
  });

  document.getElementById("editorFieldsContainer").addEventListener("input", (e) => {
    const target = e.target;
    if (target && target.hasAttribute("data-col")) {
      handleInlineEditorInput(target);
    }
  });

  document.getElementById("resetSchoolBtn").addEventListener("click", resetActiveSchoolOverrides);

  // Generate button
  document.getElementById("generateBtn").addEventListener("click", runGeneration);

  // Output download & preview buttons
  document.getElementById("downloadAllZipBtn").addEventListener("click", () => {
    if (state.allZipBlob) {
      triggerBlobDownload(state.allZipBlob, "KHC_Communications_Output.zip");
    }
  });

  document.getElementById("saveToFolderBtn").addEventListener("click", saveDirectlyToFolder);

  document.getElementById("outputSchoolsList").addEventListener("click", async (e) => {
    const previewGenBtn = e.target.closest(".preview-generated-docx");
    if (previewGenBtn) {
      const sIdx = Number(previewGenBtn.dataset.sidx);
      const fIdx = Number(previewGenBtn.dataset.fidx);
      const school = state.generatedSchools[sIdx];
      const fileObj = school?.files[fIdx];
      if (school && fileObj) {
        if (fileObj.ext === "pdf") {
          const pdfBlob = new Blob([fileObj.bytes], { type: PDF_MIME });
          const pdfUrl = URL.createObjectURL(pdfBlob);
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
      const sIdx = Number(singleBtn.dataset.sidx);
      const fIdx = Number(singleBtn.dataset.fidx);
      const fileObj = state.generatedSchools[sIdx]?.files[fIdx];
      if (fileObj) {
        const blob = new Blob([fileObj.bytes], {
          type: fileObj.mime || DOCX_MIME,
        });
        triggerBlobDownload(blob, fileObj.name);
      }
      return;
    }

    const schoolZipBtn = e.target.closest(".download-school-zip");
    if (schoolZipBtn) {
      const sIdx = Number(schoolZipBtn.dataset.sidx);
      const school = state.generatedSchools[sIdx];
      if (school) {
        const z = new JSZip();
        const folder = z.folder(school.folderName);
        for (const f of school.files) {
          if (f.subfolder) {
            folder.folder(f.subfolder).file(f.name, f.bytes);
          } else {
            folder.file(f.name, f.bytes);
          }
        }
        const blob = await z.generateAsync({ type: "blob", compression: "DEFLATE" });
        triggerBlobDownload(blob, `${school.folderName}.zip`);
      }
    }
  });

  if (typeof wireOutlookQueueEvents === "function") {
    wireOutlookQueueEvents();
  }

  // Non-blocking auto-load of default Excel & Updated Templates
  loadDefaultUploads();
}

document.addEventListener("DOMContentLoaded", initApp);
