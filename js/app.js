/* KHC Communication Merge Studio — Application State, Ingestion, Generation & Event Wiring */

const EXPECTED_SCHOOL_TEMPLATES = [
  { name: "SCHOOL - Email 1 - Mth00.docx", dateCol: "Save the Date", fyPattern: null },
  { name: "SCHOOL - Email 2 - Mth00.docx", dateCol: "Kickoff Date", fyPattern: null },
  { name: "SCHOOL - Email 3 - Mth00.docx", dateCol: "Mid Event", fyPattern: null },
  { name: "SCHOOL - Email 4 - Mth00.docx", dateCol: "Last Chance", fyPattern: null },
  { name: "SCHOOL - Staff Email - Mon00.docx", dateCol: "Save the Date", fyPattern: null },
  {
    name: "SCHOOL - FY27 Social Media.docx",
    dateCol: null,
    fyPattern: /^SCHOOL\s*-\s*FY\d{2}\s+Social Media\.docx$/i,
  },
];

const EXPECTED_SECRETARY_TEMPLATES = [
  {
    name: "1 TEMPLATE - FY27 Communication Plan.docx",
    dateCol: null,
    fyPattern: /^1\s+TEMPLATE\s*-\s*FY\d{2}\s+Communication Plan\.docx$/i,
  },
  {
    name: "2 TEMPLATE - FY27 Staff.docx",
    dateCol: "Staff Email Date",
    fyPattern: /^2\s+TEMPLATE\s*-\s*FY\d{2}\s+Staff\.docx$/i,
  },
  {
    name: "3 TEMPLATE - AHA Led Kickoff Reminder.docx",
    dateCol: "Date: AHA Led Kickoff Reminder",
    fyPattern: /^3\s+TEMPLATE\s*-\s*(?:FY\d{2}\s+)?AHA Led Kickoff Reminder\.docx$/i,
  },
  {
    name: "3 TEMPLATE - School Led Kickoff Reminder.docx",
    dateCol: "Date: School Led Kickoff Reminder",
    fyPattern: /^3\s+TEMPLATE\s*-\s*(?:FY\d{2}\s+)?School Led Kickoff Reminder\.docx$/i,
  },
  {
    name: "4 TEMPLATE - FY27 Save the Date.docx",
    dateCol: "Save the Date",
    fyPattern: /^4\s+TEMPLATE\s*-\s*FY\d{2}\s+Save the Date\.docx$/i,
  },
  {
    name: "5 TEMPLATE - FY27 Kickoff.docx",
    dateCol: "Kickoff Date",
    fyPattern: /^5\s+TEMPLATE\s*-\s*FY\d{2}\s+Kickoff\.docx$/i,
  },
  {
    name: "6 TEMPLATE - FY27 Mid Event.docx",
    dateCol: "Mid Event",
    fyPattern: /^6\s+TEMPLATE\s*-\s*FY\d{2}\s+Mid Event\.docx$/i,
  },
  {
    name: "7 TEMPLATE - FY27 Final Social Media Reminder.docx",
    dateCol: "Final Social Media",
    fyPattern: /^7\s+TEMPLATE\s*-\s*FY\d{2}\s+Final Social Media Reminder\.docx$/i,
  },
  {
    name: "8 TEMPLATE - FY27 Last Chance.docx",
    dateCol: "Last Chance",
    fyPattern: /^8\s+TEMPLATE\s*-\s*FY\d{2}\s+Last Chance\.docx$/i,
  },
];

const REQUIRED_EXCEL_COLUMNS = [
  "School Name",
  "Volunteer Name",
  "Comms Name",
  "Friendly URL",
  "Kickoff Date",
  "Donations Due Date",
  "Incentives",
  "Google Drive Folder Link",
  "Save the Date",
  "Save the Date Teacher Date",
  "Mid Event",
  "Mid Event Teacher Date",
  "Last Chance",
  "Last Chance Teacher Date",
];

// Application State
const state = {
  schools: [], // Parsed school row objects + { _selected, _original, _modifiedCols }
  excelColumns: [], // Ordered list of column headers from uploaded Excel sheet
  excelDateColumns: new Set(), // Column headers detected as Excel dates
  templates: new Map(), // Map<templateId, { id, name, buf, category, dateCol, placeholders }>
  groupToggles: {
    school: true,
    secretary: true,
    extra: true,
  },
  outputFormat: "docx", // "docx" | "pdf" | "both"
  isGenerating: false,
  generatedSchools: [], // [{ schoolIdx, schoolName, folderName, files: [{ name, ext, mime, subfolder, relPath, templateId, bytes }] }]
  allZipBlob: null,
  preview: {
    schoolIdx: 0,
    templateId: "",
    editorOpen: true,
    fitWidth: true,
    renderSeq: 0,
    debounceTimer: null,
    lastRenderedTemplateId: "",
    activeBlobUrls: [],
  },
};

// ---------------- Template Classification, Ordering & Output Naming ----------------

function findExpectedDef(list, fileName) {
  const lower = fileName.toLowerCase();
  return (
    list.find((item) => item.name.toLowerCase() === lower) ||
    list.find((item) => item.fyPattern && item.fyPattern.test(fileName)) ||
    null
  );
}

function matchTemplatesAgainstExpected(loadedItems, expectedDefs) {
  const usedIds = new Set();
  const slots = [];

  for (const exp of expectedDefs) {
    const match = loadedItems.find(
      (it) =>
        !usedIds.has(it.id) &&
        (it.name.toLowerCase() === exp.name.toLowerCase() ||
          (exp.fyPattern && exp.fyPattern.test(it.name)))
    );
    if (match) {
      usedIds.add(match.id);
    }
    slots.push({ expected: exp, matched: match || null });
  }

  const unmatchedLoaded = loadedItems.filter((it) => !usedIds.has(it.id));
  return { slots, unmatchedLoaded };
}

function inferDateColumnForTemplate(fileName) {
  const schoolMatch = findExpectedDef(EXPECTED_SCHOOL_TEMPLATES, fileName);
  if (schoolMatch) return schoolMatch.dateCol;
  const secMatch = findExpectedDef(EXPECTED_SECRETARY_TEMPLATES, fileName);
  if (secMatch) return secMatch.dateCol;

  if (/email\s*1/i.test(fileName) || /save\s*the\s*date/i.test(fileName) || /staff\s*email/i.test(fileName)) {
    return "Save the Date";
  }
  if (/email\s*2/i.test(fileName) || /kickoff/i.test(fileName)) return "Kickoff Date";
  if (/email\s*3/i.test(fileName) || /mid\s*event/i.test(fileName)) return "Mid Event";
  if (/email\s*4/i.test(fileName) || /last\s*chance/i.test(fileName)) return "Last Chance";
  return null;
}

function classifyTemplate(fileName, relativePath = "", forcedCategory = null) {
  if (forcedCategory === "secretary" || forcedCategory === "school") {
    return forcedCategory;
  }

  const normPath = String(relativePath || "").replace(/\\/g, "/").toLowerCase();
  const pathSegments = normPath.split("/").slice(0, -1);

  if (pathSegments.some((seg) => seg.includes("secretary"))) {
    return "secretary";
  }
  if (pathSegments.some((seg) => seg === "templates")) {
    return "school";
  }

  if (
    findExpectedDef(EXPECTED_SECRETARY_TEMPLATES, fileName) ||
    /^\d*\s*TEMPLATE\s*-/i.test(fileName)
  ) {
    return "secretary";
  }

  if (
    findExpectedDef(EXPECTED_SCHOOL_TEMPLATES, fileName) ||
    /^SCHOOL\s*-/i.test(fileName)
  ) {
    return "school";
  }

  return "extra";
}

function makeTemplateId(category, fileName) {
  return `${category}:${fileName.toLowerCase()}`;
}

function resolveOutputFileSpec(tmpl, row, mergeInfo, folderOverride = null) {
  const safeSchool = (mergeInfo && mergeInfo.safeSchoolName) || "Template Preview";
  const folderName = folderOverride || safeSchool;

  let outputName = tmpl.name
    .replace(/SCHOOL/g, () => safeSchool)
    .replace(/TEMPLATE/g, () => safeSchool);

  if (tmpl.dateCol && row) {
    const fileDate = formatDateFilename(row[tmpl.dateCol]);
    if (fileDate) {
      outputName = outputName.replace(/Mth00/g, fileDate).replace(/Mon00/g, fileDate);
    }
  }

  const pdfOutputName = /\.docx$/i.test(outputName)
    ? outputName.replace(/\.docx$/i, ".pdf")
    : `${outputName}.pdf`;

  const subfolder = tmpl.category === "secretary" ? "Secretary Emails" : "";
  const relPathInSchool = subfolder ? `${subfolder}/${outputName}` : outputName;
  const pdfRelPathInSchool = subfolder ? `${subfolder}/${pdfOutputName}` : pdfOutputName;
  const fullRelPath = `${folderName}/${relPathInSchool}`;
  const pdfFullRelPath = `${folderName}/${pdfRelPathInSchool}`;

  return {
    outputName,
    pdfOutputName,
    subfolder,
    relPathInSchool,
    pdfRelPathInSchool,
    fullRelPath,
    pdfFullRelPath,
  };
}

function getOrderedTemplates({ includeDisabledGroups = false } = {}) {
  const byCategory = {
    school: [],
    secretary: [],
    extra: [],
  };
  for (const item of state.templates.values()) {
    byCategory[item.category]?.push(item);
  }

  function orderAgainstExpected(loadedItems, expectedDefs) {
    const { slots, unmatchedLoaded } = matchTemplatesAgainstExpected(loadedItems, expectedDefs);
    return [...slots.filter((s) => s.matched).map((s) => s.matched), ...unmatchedLoaded];
  }

  const orderedSchool = orderAgainstExpected(byCategory.school, EXPECTED_SCHOOL_TEMPLATES);
  const orderedSecretary = orderAgainstExpected(byCategory.secretary, EXPECTED_SECRETARY_TEMPLATES);
  const orderedExtra = [...byCategory.extra].sort((a, b) => a.name.localeCompare(b.name));

  const result = [];
  if (includeDisabledGroups || state.groupToggles.school) {
    result.push(...orderedSchool);
  }
  if (includeDisabledGroups || state.groupToggles.secretary) {
    result.push(...orderedSecretary);
  }
  if (includeDisabledGroups || state.groupToggles.extra) {
    result.push(...orderedExtra);
  }
  return result;
}

// ---------------- File & Workbook Ingestion ----------------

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

function showUploadError(message) {
  const statusEl = document.getElementById("excelStatus");
  if (!statusEl) return;
  statusEl.classList.remove("hidden", "status-ok", "status-warn");
  statusEl.classList.add("status-err");
  statusEl.textContent = message;
}

function parseExcelBuffer(buffer, fileName) {
  const { selectedSheetName, orderedHeaders, detectedDateCols, normalizedRows } =
    parseExcelWorkbook(buffer);

  clearGeneratedOutputs();
  state.excelColumns = orderedHeaders;
  state.excelDateColumns = detectedDateCols;

  // Filter out empty / blank School Name rows and snapshot original values for reset
  const validSchools = normalizedRows
    .filter((r) => !isMissing(r["School Name"]) && cleanStr(r["School Name"]) !== "")
    .map((r) => ({
      ...r,
      _selected: true,
      _original: { ...r },
      _modifiedCols: new Set(),
    }));

  // Check missing columns
  const presentCols = new Set(orderedHeaders);
  const missingCols = REQUIRED_EXCEL_COLUMNS.filter((c) => !presentCols.has(c));

  state.schools = validSchools;
  state.preview.schoolIdx = 0;

  document.getElementById("excelFileName").textContent = fileName;
  document.getElementById("excelMeta").textContent =
    `Sheet: "${selectedSheetName}" · ${validSchools.length} school${validSchools.length === 1 ? "" : "s"} found`;

  const statusEl = document.getElementById("excelStatus");
  statusEl.classList.remove("hidden", "status-ok", "status-warn", "status-err");

  if (validSchools.length === 0) {
    statusEl.classList.add("status-err");
    statusEl.textContent = "No rows with a non-empty 'School Name' column were found.";
  } else if (missingCols.length > 0) {
    statusEl.classList.add("status-warn");
    statusEl.textContent = `Loaded ${validSchools.length} schools. Missing column(s): ${missingCols.join(", ")}`;
  } else {
    statusEl.classList.add("status-ok");
    statusEl.textContent = `Loaded ${validSchools.length} school${validSchools.length === 1 ? "" : "s"} — all 14 core merge columns verified.`;
  }

  renderSchoolsTable();
  syncLiveStudioControls({ reloadEditor: true, triggerRender: true });
  updateGenerateButtonState();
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

function registerTemplateBuffer(fileName, arrayBuffer, relativePath = "", forcedCategory = null) {
  const category = classifyTemplate(fileName, relativePath, forcedCategory);
  const id = makeTemplateId(category, fileName);
  const dateCol = inferDateColumnForTemplate(fileName);

  state.templates.set(id, {
    id,
    name: fileName,
    buf: arrayBuffer,
    category,
    dateCol,
    placeholders: null,
  });
}

async function ingestFilesList(fileEntries, forcedCategory = null) {
  let excelCandidate = null;

  for (const { file, path } of fileEntries) {
    if (shouldIgnorePath(path)) continue;
    const lower = file.name.toLowerCase();

    if (lower.endsWith(".zip")) {
      await ingestZipArchive(file);
      continue;
    }

    if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) {
      if (!excelCandidate || lower.includes("comms merge")) {
        excelCandidate = file;
      }
    } else if (lower.endsWith(".docx")) {
      const buf = await file.arrayBuffer();
      registerTemplateBuffer(file.name, buf, path, forcedCategory);
    }
  }

  if (excelCandidate) {
    const buf = await excelCandidate.arrayBuffer();
    parseExcelBuffer(buf, excelCandidate.name);
  }

  renderTemplateChecklists();
  syncLiveStudioControls({ reloadEditor: false, triggerRender: true });
  updateGenerateButtonState();
}

async function ingestZipArchive(zipFile) {
  const zip = await JSZip.loadAsync(await zipFile.arrayBuffer());
  let excelEntry = null;

  for (const [relPath, entry] of Object.entries(zip.files)) {
    if (entry.dir || shouldIgnorePath(relPath)) continue;
    const baseName = relPath.split("/").pop();
    const lower = baseName.toLowerCase();

    if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) {
      if (!excelEntry || lower.includes("comms merge")) {
        excelEntry = { baseName, entry };
      }
    } else if (lower.endsWith(".docx")) {
      const buf = await entry.async("arraybuffer");
      registerTemplateBuffer(baseName, buf, relPath, null);
    }
  }

  if (excelEntry) {
    const buf = await excelEntry.entry.async("arraybuffer");
    parseExcelBuffer(buf, excelEntry.baseName);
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
  const mergeInfo = row ? buildReplacements(row) : null;
  const spec = resolveOutputFileSpec(tmpl, row, mergeInfo);

  const bytes = mergeInfo
    ? await generateMergedDocx(tmpl.buf, mergeInfo, { previewFast: false })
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
    const mergeInfo = row ? buildReplacements(row) : null;
    const spec = resolveOutputFileSpec(tmpl, row, mergeInfo);

    const docxBytes = mergeInfo
      ? await generateMergedDocx(tmpl.buf, mergeInfo, { previewFast: true })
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

function allocateUniqueFolderName(baseFolder, usedFoldersLower) {
  let candidate = baseFolder || "School";
  let suffix = 2;
  while (usedFoldersLower.has(candidate.toLowerCase())) {
    candidate = `${baseFolder} (${suffix})`;
    suffix++;
  }
  usedFoldersLower.add(candidate.toLowerCase());
  return candidate;
}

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
    // Pre-extract each template's ZIP entries once so batch merging avoids redundant decompression
    const templateCache = new Map();
    for (const tmpl of templates) {
      templateCache.set(tmpl.id, await prepareTemplateCache(tmpl.buf));
    }

    for (const { row, schoolIdx } of selectedEntries) {
      const mergeInfo = buildReplacements(row);
      const uniqueFolderName = allocateUniqueFolderName(mergeInfo.safeSchoolName, usedFoldersLower);
      const schoolFolderZip = masterZip.folder(uniqueFolderName);
      const schoolFiles = [];

      for (const tmpl of templates) {
        progressText.textContent = `Merging ${mergeInfo.schoolName} — ${tmpl.name}...`;
        const docxBytes = await generateMergedDocx(tmpl.buf, mergeInfo, {
          previewFast: !includeDocx,
          cachedTemplate: templateCache.get(tmpl.id),
        });
        const spec = resolveOutputFileSpec(tmpl, row, mergeInfo, uniqueFolderName);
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
  setTimeout(() => URL.revokeObjectURL(url), 5000);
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

function wireDropzone(el, onDropEntries) {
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
      showUploadError(`Could not load dropped files: ${err.message || err}`);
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

function initApp() {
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

  // Quick Load inputs
  document.getElementById("projectFolderInput").addEventListener("change", async (e) => {
    try {
      const files = Array.from(e.target.files || []).map((f) => ({
        file: f,
        path: f.webkitRelativePath || f.name,
      }));
      await ingestFilesList(files);
    } catch (err) {
      console.error("Project folder load failed:", err);
      showUploadError(`Could not load project folder: ${err.message || err}`);
    } finally {
      e.target.value = "";
    }
  });

  document.getElementById("zipBundleInput").addEventListener("change", async (e) => {
    try {
      const f = e.target.files && e.target.files[0];
      if (f) {
        await ingestZipArchive(f);
        renderTemplateChecklists();
        syncLiveStudioControls({ reloadEditor: false, triggerRender: true });
        updateGenerateButtonState();
      }
    } catch (err) {
      console.error("ZIP bundle load failed:", err);
      showUploadError(`Could not read .zip archive: ${err.message || err}`);
    } finally {
      e.target.value = "";
    }
  });

  // Individual Excel input
  document.getElementById("excelInput").addEventListener("change", async (e) => {
    try {
      const f = e.target.files && e.target.files[0];
      if (f) {
        parseExcelBuffer(await f.arrayBuffer(), f.name);
      }
    } catch (err) {
      console.error("Excel load failed:", err);
      showUploadError(`Could not read Excel file: ${err.message || err}`);
    } finally {
      e.target.value = "";
    }
  });

  // Individual & Folder Template inputs
  document.getElementById("templatesInput").addEventListener("change", async (e) => {
    try {
      const files = Array.from(e.target.files || []).map((f) => ({ file: f, path: f.name }));
      await ingestFilesList(files, null);
    } catch (err) {
      console.error("Templates load failed:", err);
      showUploadError(`Could not load Word templates: ${err.message || err}`);
    } finally {
      e.target.value = "";
    }
  });

  document.getElementById("templatesFolderInput").addEventListener("change", async (e) => {
    try {
      const files = Array.from(e.target.files || []).map((f) => ({
        file: f,
        path: f.webkitRelativePath || f.name,
      }));
      await ingestFilesList(files, "school");
    } catch (err) {
      console.error("Templates folder load failed:", err);
      showUploadError(`Could not load Templates folder: ${err.message || err}`);
    } finally {
      e.target.value = "";
    }
  });

  document.getElementById("secretaryFolderInput").addEventListener("change", async (e) => {
    try {
      const files = Array.from(e.target.files || []).map((f) => ({
        file: f,
        path: f.webkitRelativePath || f.name,
      }));
      await ingestFilesList(files, "secretary");
    } catch (err) {
      console.error("Secretary folder load failed:", err);
      showUploadError(`Could not load Secretary folder: ${err.message || err}`);
    } finally {
      e.target.value = "";
    }
  });

  // Template Group Checkboxes
  document.getElementById("includeSchoolTemplates").addEventListener("change", (e) => {
    state.groupToggles.school = e.target.checked;
    renderTemplateChecklists();
    updateGenerateButtonState();
  });

  document.getElementById("includeSecretaryTemplates").addEventListener("change", (e) => {
    state.groupToggles.secretary = e.target.checked;
    renderTemplateChecklists();
    updateGenerateButtonState();
  });

  document.getElementById("includeExtraTemplates").addEventListener("change", (e) => {
    state.groupToggles.extra = e.target.checked;
    renderTemplateChecklists();
    updateGenerateButtonState();
  });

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
    clearGeneratedOutputs();
    revokeActivePreviewBlobs();
    const { renderEl, styleEl } = getPreviewStageContainers();
    if (renderEl) renderEl.replaceChildren();
    if (styleEl) styleEl.replaceChildren();
    renderTemplateChecklists();
    syncLiveStudioControls({ reloadEditor: false, triggerRender: false });
    updateGenerateButtonState();
  });

  // Drag-and-drop zones
  wireDropzone(document.getElementById("bundleDropzone"), (entries) => ingestFilesList(entries));
  wireDropzone(document.getElementById("excelDropzone"), (entries) => ingestFilesList(entries));
  wireDropzone(document.getElementById("templatesDropzone"), (entries) => ingestFilesList(entries));

  // School selection checkboxes & Live Preview button in Step 3
  document.getElementById("selectAllSchools").addEventListener("change", (e) => {
    const checked = e.target.checked;
    state.schools.forEach((s) => {
      s._selected = checked;
    });
    document.querySelectorAll(".school-row-check").forEach((cb) => {
      cb.checked = checked;
    });
    syncSelectedSchoolsCount();
  });

  document.getElementById("schoolsTableBody").addEventListener("change", (e) => {
    if (e.target.classList.contains("school-row-check")) {
      const idx = Number(e.target.dataset.idx);
      if (state.schools[idx]) {
        state.schools[idx]._selected = e.target.checked;
        syncSelectedSchoolsCount();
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
        openStudioForSchoolAndTemplate(school.schoolIdx, fileObj.templateId);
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
}

document.addEventListener("DOMContentLoaded", initApp);
