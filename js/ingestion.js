/* KHC Communication Merge Studio — Workbook, Template, ZIP/Folder & Default Ingestion */

function parseExcelBuffer(buffer, fileName, { syncStudio = true } = {}) {
  const { selectedSheetName, orderedHeaders, detectedDateCols, normalizedRows } =
    parseExcelWorkbook(buffer);

  clearGeneratedOutputs();
  state.excelColumns = orderedHeaders;
  state.excelDateColumns = detectedDateCols;
  if (state.outlookQueue && state.outlookQueue.userOverrides) {
    state.outlookQueue.userOverrides.clear();
  }

  // Filter out empty / blank School Name rows and snapshot original values for reset
  const validSchools = normalizedRows
    .filter((rawRow) => !isMissing(rawRow["School Name"]) && cleanStr(rawRow["School Name"]) !== "")
    .map((rawRow) => {
      const schoolRow = {
        ...rawRow,
        _selected: false,
        _original: { ...rawRow },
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

  const presentColumns = new Set(orderedHeaders);
  const missingColumns = REQUIRED_EXCEL_COLUMNS.filter(
    (requiredColumn) => !presentColumns.has(requiredColumn)
  );

  state.schools = validSchools;
  state.preview.schoolIdx = -1;
  state.schoolPicker.query = "";
  state.schoolPicker.activeIndex = -1;
  state.schoolPicker.isOpen = false;
  state.schoolPicker.selectedOrder = [];
  const searchInputElement = document.getElementById("schoolSearchInput");
  if (searchInputElement) searchInputElement.value = "";

  renderExcelLoadStatus(fileName, selectedSheetName, validSchools.length, missingColumns);
  renderSchoolPicker();
  renderSchoolsTable();
  if (syncStudio) {
    syncUiAfterDataChange({ reloadEditor: true, triggerRender: true });
  }
}

function shouldIgnorePath(relativePath) {
  const parts = String(relativePath || "").replace(/\\/g, "/").split("/");
  const base = parts[parts.length - 1];
  if (!base || base.startsWith("~$") || base.startsWith(".")) return true;
  return parts.some(
    (pathSegment) => pathSegment.toLowerCase() === "output" || pathSegment === "__MACOSX"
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

function syncUiAfterDataChange({
  reloadEditor = false,
  triggerRender = true,
  resetQueueOverrides = false,
} = {}) {
  renderTemplateChecklists();
  renderSchoolPicker();
  syncDefaultActionButtons();
  syncLiveStudioControls({ reloadEditor, triggerRender });
  updateGenerateButtonState();
  rebuildOutlookQueue(resetQueueOverrides ? { resetOverrides: true } : undefined);
}

function clearTemplatesState({ revokeBlobs = true } = {}) {
  state.templates.clear();
  state.preview.templateId = "";
  state.preview.lastRenderedTemplateId = "";
  clearGeneratedOutputs();
  if (revokeBlobs) {
    revokeActivePreviewBlobs();
    const { renderEl, styleEl, fontStyleEl } = getPreviewStageContainers();
    if (renderEl) renderEl.replaceChildren();
    if (styleEl) styleEl.replaceChildren();
    if (fontStyleEl) fontStyleEl.replaceChildren();
  }
}

async function ingestNormalizedEntries(descriptors, forcedCategory = null) {
  let excelCandidate = null;
  let reloadedExcel = false;
  let loadedDocxCount = 0;

  for (const entryDescriptor of descriptors) {
    if (shouldIgnorePath(entryDescriptor.path)) continue;
    const lower = entryDescriptor.name.toLowerCase();

    if (lower.endsWith(".zip")) {
      const zipArrayBuffer = await entryDescriptor.readArrayBuffer();
      const zipIngestResult = await ingestZipArchive(
        { arrayBuffer: async () => zipArrayBuffer },
        { syncStudio: false }
      );
      reloadedExcel = reloadedExcel || zipIngestResult.reloadedExcel;
      loadedDocxCount += zipIngestResult.loadedDocxCount;
      continue;
    }

    if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) {
      if (!excelCandidate || isPreferredExcelFilename(lower)) {
        excelCandidate = entryDescriptor;
      }
    } else if (lower.endsWith(".docx")) {
      state.defaults.templatesLoadedByUser = true;
      const fileArrayBuffer = await entryDescriptor.readArrayBuffer();
      await validateAndRegisterTemplate(
        entryDescriptor.name,
        fileArrayBuffer,
        entryDescriptor.path,
        forcedCategory
      );
      loadedDocxCount++;
    }
  }

  if (loadedDocxCount > 0) {
    state.defaults.templatesLoadedByUser = true;
    state.defaults.templatesAreDefault = false;
    clearUploadStatus("templateStatus");
  }

  if (excelCandidate) {
    const fileArrayBuffer = await excelCandidate.readArrayBuffer();
    parseExcelBuffer(fileArrayBuffer, excelCandidate.name, { syncStudio: false });
    reloadedExcel = true;
  }

  return { reloadedExcel, loadedDocxCount };
}

async function ingestFilesList(fileEntries, forcedCategory = null) {
  const descriptors = (fileEntries || []).map(({ file, path }) => ({
    name: file.name,
    path: path || file.name,
    readArrayBuffer: () => file.arrayBuffer(),
  }));
  const result = await ingestNormalizedEntries(descriptors, forcedCategory);
  syncUiAfterDataChange({ reloadEditor: result.reloadedExcel, triggerRender: true });
  return result;
}

async function ingestZipArchive(zipFile, { syncStudio = true } = {}) {
  const zip = await JSZip.loadAsync(await zipFile.arrayBuffer());
  const descriptors = [];
  for (const [rawRelativePath, entry] of Object.entries(zip.files)) {
    const relativePath = rawRelativePath.replace(/\\/g, "/");
    if (entry.dir) continue;
    const baseName = relativePath.split("/").pop();
    if (!baseName) continue;
    descriptors.push({
      name: baseName,
      path: relativePath,
      readArrayBuffer: () => entry.async("arraybuffer"),
    });
  }

  const result = await ingestNormalizedEntries(descriptors, null);
  if (syncStudio) {
    syncUiAfterDataChange({ reloadEditor: result.reloadedExcel, triggerRender: true });
  }
  return result;
}

// Traverse dropped folders recursively via webkitGetAsEntry
async function readDroppedItems(dataTransfer) {
  const results = [];
  const items = Array.from(dataTransfer.items || []);

  async function traverseEntry(entry, prefix = "") {
    if (!entry) return;
    if (entry.isFile) {
      const file = await new Promise((resolve, reject) => entry.file(resolve, reject));
      results.push({ file, path: prefix + file.name });
    } else if (entry.isDirectory) {
      if (entry.name.toLowerCase() === "output" || entry.name === "__MACOSX") return;
      const reader = entry.createReader();
      let batch = [];
      do {
        batch = await new Promise((resolve, reject) => reader.readEntries(resolve, reject));
        for (const child of batch) {
          await traverseEntry(child, `${prefix}${entry.name}/`);
        }
      } while (batch.length > 0);
    }
  }

  if (items.length > 0 && typeof items[0].webkitGetAsEntry === "function") {
    const entries = items
      .map((transferItem) => transferItem.webkitGetAsEntry())
      .filter(Boolean);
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

async function loadDefaultTemplates({ force = false, syncStudio = true } = {}) {
  const manifest = getDefaultManifest();
  if (!manifest || !Array.isArray(manifest.templates) || manifest.templates.length === 0) {
    return false;
  }
  if (!force && state.defaults.templatesLoadedByUser) {
    return false;
  }
  if (force) {
    state.defaults.templatesLoadedByUser = false;
    clearTemplatesState({ revokeBlobs: true });
    renderTemplateChecklists();
  }

  state.defaults.loadingTemplates = true;
  syncDefaultActionButtons();

  const total = manifest.templates.length;
  let fetchedCount = 0;
  showUploadInfo(`Loading default templates (0 / ${total})...`, "templateStatus");

  try {
    const loadedAssets = [];
    const batchSize = isFileProtocol() ? 1 : 4;

    for (let i = 0; i < manifest.templates.length; i += batchSize) {
      if (!force && state.defaults.templatesLoadedByUser) {
        return false;
      }
      const slice = manifest.templates.slice(i, i + batchSize);
      const buffers = await Promise.all(
        slice.map(async (item) => {
          const fileArrayBuffer = await loadDefaultAssetBuffer(item);
          fetchedCount++;
          if (force || !state.defaults.templatesLoadedByUser) {
            showUploadInfo(
              `Loading default templates (${fetchedCount} / ${total})...`,
              "templateStatus"
            );
          }
          return { item, fileArrayBuffer };
        })
      );
      loadedAssets.push(...buffers);
    }

    if (!force && state.defaults.templatesLoadedByUser) {
      return false;
    }

    for (const { item, fileArrayBuffer } of loadedAssets) {
      if (!force && state.defaults.templatesLoadedByUser) {
        return false;
      }
      await validateAndRegisterTemplate(item.name, fileArrayBuffer, item.path, item.category);
    }

    state.defaults.templatesAreDefault = true;
    clearUploadStatus("templateStatus");

    if (syncStudio) {
      syncUiAfterDataChange({ reloadEditor: false, triggerRender: true });
    }
    return true;
  } catch (err) {
    if (!state.defaults.templatesLoadedByUser && state.templates.size === 0) {
      clearUploadStatus("templateStatus");
    }
    throw err;
  } finally {
    state.defaults.loadingTemplates = false;
    syncDefaultActionButtons();
  }
}

async function loadDefaultUploads() {
  let loadedTemplates = false;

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

  if (loadedTemplates) {
    syncUiAfterDataChange({ reloadEditor: false, triggerRender: true });
  }

  syncDefaultActionButtons();
}
