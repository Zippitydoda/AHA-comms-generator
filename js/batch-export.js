/* KHC Communication Merge Studio — Single Preview Downloads, Batch Generation & Folder Save */

async function downloadCurrentPreviewDocx() {
  const activeTemplate = state.templates.get(state.preview.templateId);
  if (!activeTemplate) return;

  const row = getActivePreviewSchool();
  const mergeInfo = row ? buildReplacements(row, state.excelDateColumns) : null;
  const outputSpec = resolveOutputFileSpec(activeTemplate, row, mergeInfo);

  const bytes = mergeInfo
    ? await generateMergedDocx(activeTemplate.buf, mergeInfo, {
        previewFast: false,
        cachedTemplate: await getOrCreateTemplateCache(activeTemplate),
      })
    : new Uint8Array(activeTemplate.buf);

  triggerBlobDownload(new Blob([bytes], { type: DOCX_MIME }), outputSpec.outputName);
}

async function downloadCurrentPreviewPdf() {
  const activeTemplate = state.templates.get(state.preview.templateId);
  if (!activeTemplate) return;

  const downloadPdfButton = document.getElementById("downloadSinglePreviewPdfBtn");
  const downloadPdfLabel = document.getElementById("downloadSinglePreviewPdfLabel");
  downloadPdfButton.disabled = true;
  downloadPdfLabel.textContent = "Building PDF...";

  try {
    const row = getActivePreviewSchool();
    const mergeInfo = row
      ? buildReplacements(row, state.excelDateColumns)
      : null;
    const outputSpec = resolveOutputFileSpec(activeTemplate, row, mergeInfo);

    const docxBytes = mergeInfo
      ? await generateMergedDocx(activeTemplate.buf, mergeInfo, {
          previewFast: true,
          cachedTemplate: await getOrCreateTemplateCache(activeTemplate),
        })
      : new Uint8Array(activeTemplate.buf);

    const stripEmailHeaderBlock = isSchoolEmailPdfHeaderStripTarget(activeTemplate);
    const pdfBytes = await generatePdfFromDocxBytes(docxBytes, {
      stripEmailHeaderBlock,
    });
    triggerBlobDownload(
      new Blob([pdfBytes], { type: PDF_MIME }),
      outputSpec.pdfOutputName,
    );
  } catch (err) {
    console.error("PDF export failed:", err);
    setSyncStatus("error", `PDF export error: ${err.message || err}`);
  } finally {
    downloadPdfButton.disabled = !state.templates.has(state.preview.templateId);
    downloadPdfLabel.textContent = "Download .pdf";
  }
}

async function generateSchoolPackageFiles({
  row,
  schoolIdx,
  templates,
  templateCache,
  masterZip,
  usedFolderNamesLower,
  includeDocx,
  includePdf,
  onStepProgress,
}) {
  const mergeInfo = buildReplacements(row, state.excelDateColumns);
  const uniqueFolderName = allocateUniqueFolderName(
    mergeInfo.safeSchoolName,
    usedFolderNamesLower,
  );
  const schoolFolderZip = masterZip.folder(uniqueFolderName);
  const schoolFiles = [];
  const usedRelativePathsLower = new Set();

  for (const templateRecord of templates) {
    onStepProgress(`Merging ${mergeInfo.schoolName} — ${templateRecord.name}...`, false);
    const docxBytes = await generateMergedDocx(templateRecord.buf, mergeInfo, {
      previewFast: !includeDocx,
      cachedTemplate: templateCache.get(templateRecord.id),
    });
    const outputSpec = resolveOutputFileSpec(
      templateRecord,
      row,
      mergeInfo,
      uniqueFolderName,
      usedRelativePathsLower,
    );
    const targetZipFolder = outputSpec.subfolder
      ? schoolFolderZip.folder(outputSpec.subfolder)
      : schoolFolderZip;

    if (includeDocx) {
      targetZipFolder.file(outputSpec.outputName, docxBytes);
      schoolFiles.push({
        name: outputSpec.outputName,
        ext: "docx",
        mime: DOCX_MIME,
        subfolder: outputSpec.subfolder,
        relPath: outputSpec.relPathInSchool,
        templateId: templateRecord.id,
        bytes: docxBytes,
      });
      onStepProgress(null, true);
    }

    if (includePdf) {
      onStepProgress(
        `Rendering PDF ${mergeInfo.schoolName} — ${outputSpec.pdfOutputName}...`,
        false,
      );
      const stripEmailHeaderBlock = isSchoolEmailPdfHeaderStripTarget(templateRecord);
      const pdfBytes = await generatePdfFromDocxBytes(docxBytes, {
        stripEmailHeaderBlock,
      });
      targetZipFolder.file(outputSpec.pdfOutputName, pdfBytes);
      schoolFiles.push({
        name: outputSpec.pdfOutputName,
        ext: "pdf",
        mime: PDF_MIME,
        subfolder: outputSpec.subfolder,
        relPath: outputSpec.pdfRelPathInSchool,
        templateId: templateRecord.id,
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

  const generateButton = document.getElementById("generateBtn");
  const progressWrap = document.getElementById("progressBarWrap");
  const progressFill = document.getElementById("progressFill");
  const progressText = document.getElementById("progressText");
  const progressCount = document.getElementById("progressCount");
  const outputSection = document.getElementById("outputSection");
  const folderBanner = document.getElementById("folderSaveBanner");

  clearGeneratedOutputs();
  state.isGenerating = true;
  generateButton.disabled = true;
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
      const progressPercent = Math.round((completed / totalTasks) * 100);
      progressFill.style.width = `${progressPercent}%`;
      progressCount.textContent = `${progressPercent}%`;
    }
  }

  const masterZip = new JSZip();
  const generatedSchools = [];
  const usedFolderNamesLower = new Set();

  try {
    const templateCache = new Map();
    for (const templateRecord of templates) {
      templateCache.set(templateRecord.id, await getOrCreateTemplateCache(templateRecord));
    }

    for (const { row, schoolIdx } of selectedEntries) {
      const schoolPackage = await generateSchoolPackageFiles({
        row,
        schoolIdx,
        templates,
        templateCache,
        masterZip,
        usedFolderNamesLower,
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
  const schoolZip = new JSZip();
  const folder = schoolZip.folder(school.folderName);
  for (const generatedFile of school.files) {
    if (generatedFile.subfolder) {
      folder.folder(generatedFile.subfolder).file(generatedFile.name, generatedFile.bytes);
    } else {
      folder.file(generatedFile.name, generatedFile.bytes);
    }
  }
  return schoolZip.generateAsync({ type: "blob", compression: "DEFLATE" });
}

async function saveDirectlyToFolder() {
  if (typeof window.showDirectoryPicker !== "function") return;
  const banner = document.getElementById("folderSaveBanner");

  try {
    const rootDirectoryHandle = await window.showDirectoryPicker({
      mode: "readwrite",
    });
    let writtenCount = 0;
    const skipped = [];

    for (const school of state.generatedSchools) {
      const schoolDirectoryHandle = await rootDirectoryHandle.getDirectoryHandle(
        school.folderName,
        {
          create: true,
        },
      );
      const subdirectoryHandleCache = new Map();

      for (const generatedFile of school.files) {
        try {
          let targetDirectoryHandle = schoolDirectoryHandle;
          if (generatedFile.subfolder) {
            if (!subdirectoryHandleCache.has(generatedFile.subfolder)) {
              const subdirectoryHandle = await schoolDirectoryHandle.getDirectoryHandle(
                generatedFile.subfolder,
                {
                  create: true,
                },
              );
              subdirectoryHandleCache.set(generatedFile.subfolder, subdirectoryHandle);
            }
            targetDirectoryHandle = subdirectoryHandleCache.get(generatedFile.subfolder);
          }

          await writeFileToDirectoryHandle(
            targetDirectoryHandle,
            generatedFile.name,
            generatedFile.bytes
          );
          writtenCount++;
        } catch (fileWriteError) {
          skipped.push(`${school.folderName}/${generatedFile.relPath}`);
        }
      }
    }

    banner.classList.remove("hidden", "status-ok", "status-warn");
    if (skipped.length > 0) {
      banner.classList.add("status-warn");
      banner.textContent = `Saved ${writtenCount} files to "${rootDirectoryHandle.name}". Skipped ${skipped.length} locked file(s) (close in Word to overwrite): ${skipped.join(", ")}`;
    } else {
      banner.classList.add("status-ok");
      banner.textContent = `Saved all ${writtenCount} documents (including Secretary Emails subfolders) inside "${rootDirectoryHandle.name}".`;
    }
  } catch (err) {
    if (err && err.name === "AbortError") return;
    banner.classList.remove("hidden", "status-ok");
    banner.classList.add("status-warn");
    banner.textContent = `Could not write to folder: ${err.message || err}`;
  }
}
