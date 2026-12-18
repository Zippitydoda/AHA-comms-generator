/* KHC Communication Merge Studio — Single Preview Downloads, Batch Generation & Folder Save */

async function downloadCurrentPreviewDocx() {
  const tmpl = state.templates.get(state.preview.templateId);
  if (!tmpl) return;

  const row = getActivePreviewSchool();
  const mergeInfo = row ? buildReplacements(row, state.excelDateColumns) : null;
  const spec = resolveOutputFileSpec(tmpl, row, mergeInfo);

  const bytes = mergeInfo
    ? await generateMergedDocx(tmpl.buf, mergeInfo, {
        previewFast: false,
        cachedTemplate: await getOrCreateTemplateCache(tmpl),
      })
    : new Uint8Array(tmpl.buf);

  triggerBlobDownload(new Blob([bytes], { type: DOCX_MIME }), spec.outputName);
}

async function downloadCurrentPreviewPdf() {
  const tmpl = state.templates.get(state.preview.templateId);
  if (!tmpl) return;

  const pdfBtn = document.getElementById("downloadSinglePreviewPdfBtn");
  const pdfLabel = document.getElementById("downloadSinglePreviewPdfLabel");
  pdfBtn.disabled = true;
  pdfLabel.textContent = "Building PDF...";

  try {
    const row = getActivePreviewSchool();
    const mergeInfo = row
      ? buildReplacements(row, state.excelDateColumns)
      : null;
    const spec = resolveOutputFileSpec(tmpl, row, mergeInfo);

    const docxBytes = mergeInfo
      ? await generateMergedDocx(tmpl.buf, mergeInfo, {
          previewFast: true,
          cachedTemplate: await getOrCreateTemplateCache(tmpl),
        })
      : new Uint8Array(tmpl.buf);

    const stripEmailHeaderBlock = isSchoolEmailPdfHeaderStripTarget(tmpl);
    const pdfBytes = await generatePdfFromDocxBytes(docxBytes, {
      stripEmailHeaderBlock,
    });
    triggerBlobDownload(
      new Blob([pdfBytes], { type: PDF_MIME }),
      spec.pdfOutputName,
    );
  } catch (err) {
    console.error("PDF export failed:", err);
    setSyncStatus("error", `PDF export error: ${err.message || err}`);
  } finally {
    pdfBtn.disabled = !state.templates.has(state.preview.templateId);
    pdfLabel.textContent = "Download .pdf";
  }
}

async function generateSchoolPackageFiles({
  row,
  schoolIdx,
  templates,
  templateCache,
  masterZip,
  usedFoldersLower,
  includeDocx,
  includePdf,
  onStepProgress,
}) {
  const mergeInfo = buildReplacements(row, state.excelDateColumns);
  const uniqueFolderName = allocateUniqueFolderName(
    mergeInfo.safeSchoolName,
    usedFoldersLower,
  );
  const schoolFolderZip = masterZip.folder(uniqueFolderName);
  const schoolFiles = [];
  const usedRelPathsLower = new Set();

  for (const tmpl of templates) {
    onStepProgress(`Merging ${mergeInfo.schoolName} — ${tmpl.name}...`, false);
    const docxBytes = await generateMergedDocx(tmpl.buf, mergeInfo, {
      previewFast: !includeDocx,
      cachedTemplate: templateCache.get(tmpl.id),
    });
    const spec = resolveOutputFileSpec(
      tmpl,
      row,
      mergeInfo,
      uniqueFolderName,
      usedRelPathsLower,
    );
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
      onStepProgress(null, true);
    }

    if (includePdf) {
      onStepProgress(
        `Rendering PDF ${mergeInfo.schoolName} — ${spec.pdfOutputName}...`,
        false,
      );
      const stripEmailHeaderBlock = isSchoolEmailPdfHeaderStripTarget(tmpl);
      const pdfBytes = await generatePdfFromDocxBytes(docxBytes, {
        stripEmailHeaderBlock,
      });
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
      onStepProgress(null, true);
    }
  }

  return {
    schoolIdx,
    schoolName: mergeInfo.schoolName,
    folderName: uniqueFolderName,
    files: schoolFiles,
  };
}

async function runGeneration() {
  const selectedEntries = getSelectedSchoolEntries();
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

  const includeDocx =
    state.outputFormat === "docx" || state.outputFormat === "both";
  const includePdf =
    state.outputFormat === "pdf" || state.outputFormat === "both";
  const totalTasks =
    selectedEntries.length *
    templates.length *
    ((includeDocx ? 1 : 0) + (includePdf ? 1 : 0));
  let completed = 0;

  function onStepProgress(statusLabel, didAdvance) {
    if (statusLabel) progressText.textContent = statusLabel;
    if (didAdvance) {
      completed++;
      const pct = Math.round((completed / totalTasks) * 100);
      progressFill.style.width = `${pct}%`;
      progressCount.textContent = `${pct}%`;
    }
  }

  const masterZip = new JSZip();
  const generatedSchools = [];
  const usedFoldersLower = new Set();

  try {
    const templateCache = new Map();
    for (const tmpl of templates) {
      templateCache.set(tmpl.id, await getOrCreateTemplateCache(tmpl));
    }

    for (const { row, schoolIdx } of selectedEntries) {
      const schoolPackage = await generateSchoolPackageFiles({
        row,
        schoolIdx,
        templates,
        templateCache,
        masterZip,
        usedFoldersLower,
        includeDocx,
        includePdf,
        onStepProgress,
      });
      generatedSchools.push(schoolPackage);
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

async function buildSchoolZipBlob(school) {
  const z = new JSZip();
  const folder = z.folder(school.folderName);
  for (const f of school.files) {
    if (f.subfolder) {
      folder.folder(f.subfolder).file(f.name, f.bytes);
    } else {
      folder.file(f.name, f.bytes);
    }
  }
  return z.generateAsync({ type: "blob", compression: "DEFLATE" });
}

async function saveDirectlyToFolder() {
  if (typeof window.showDirectoryPicker !== "function") return;
  const banner = document.getElementById("folderSaveBanner");

  try {
    const rootDirHandle = await window.showDirectoryPicker({
      mode: "readwrite",
    });
    let writtenCount = 0;
    const skipped = [];

    for (const school of state.generatedSchools) {
      const schoolDirHandle = await rootDirHandle.getDirectoryHandle(
        school.folderName,
        {
          create: true,
        },
      );
      const subDirCache = new Map();

      for (const f of school.files) {
        try {
          let targetDirHandle = schoolDirHandle;
          if (f.subfolder) {
            if (!subDirCache.has(f.subfolder)) {
              const subHandle = await schoolDirHandle.getDirectoryHandle(
                f.subfolder,
                {
                  create: true,
                },
              );
              subDirCache.set(f.subfolder, subHandle);
            }
            targetDirHandle = subDirCache.get(f.subfolder);
          }

          await writeFileToDirectoryHandle(targetDirHandle, f.name, f.bytes);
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
