/* KHC Communication Merge Studio — Template Checklists, Schools Table & Step 4 Output UI */

function formatChecklistShortLabel(fileName) {
  return fileName
    .replace(/^(\d+)\s+TEMPLATE\s*-\s*/i, "$1. ")
    .replace(/^TEMPLATE\s*-\s*/i, "")
    .replace(/^SCHOOL\s*-\s*/i, "");
}

function buildTemplateChecklistItemHtml({
  id = "",
  label,
  title,
  isLoaded,
  isExtra = false,
  isActivePreview = false,
}) {
  const classes = [
    "template-item",
    isLoaded ? "loaded clickable" : "",
    isExtra ? "extra" : "",
    isActivePreview ? "active-preview" : "",
  ]
    .filter(Boolean)
    .join(" ");
  const interactiveAttrs = isLoaded
    ? `data-template-id="${escapeHtml(id)}"`
    : "";
  const icon = isExtra ? "+" : isLoaded ? "✓" : "•";
  const innerHtml = `
        <span class="check-dot" aria-hidden="true">${icon}</span>
        <span class="t-name">${escapeHtml(label)}</span>`;

  return `
      <li class="${classes}"
          ${interactiveAttrs}
          title="${escapeHtml(title)}">
        ${isLoaded ? `<button type="button" class="template-item-btn">${innerHtml}</button>` : innerHtml}
      </li>
    `;
}

function renderSingleTemplateGroupChecklist({
  listElement,
  badgeElement,
  wrapperElement,
  expectedDefs,
  category,
}) {
  const loadedInCategory = Array.from(state.templates.values()).filter(
    (templateRecord) => templateRecord.category === category
  );
  const { slots, unmatchedLoaded } = matchTemplatesAgainstExpected(loadedInCategory, expectedDefs);
  const htmlItems = [];
  let matchedCount = 0;

  for (const { expected: expectedTemplate, matched: found } of slots) {
    if (found) matchedCount++;
    const displaySource = found ? found.name : expectedTemplate.name;
    htmlItems.push(
      buildTemplateChecklistItemHtml({
        id: found ? found.id : "",
        label: formatChecklistShortLabel(displaySource),
        title: found ? `Click to preview ${found.name}` : expectedTemplate.name,
        isLoaded: Boolean(found),
        isExtra: false,
        isActivePreview: Boolean(found && state.preview.templateId === found.id),
      })
    );
  }

  for (const extraTemplate of unmatchedLoaded) {
    htmlItems.push(
      buildTemplateChecklistItemHtml({
        id: extraTemplate.id,
        label: formatChecklistShortLabel(extraTemplate.name),
        title: `Click to preview ${extraTemplate.name}`,
        isLoaded: true,
        isExtra: true,
        isActivePreview: state.preview.templateId === extraTemplate.id,
      })
    );
  }

  listElement.innerHTML = htmlItems.join("");
  badgeElement.textContent = `${matchedCount} / ${expectedDefs.length} ready`;
  badgeElement.classList.toggle("all-ready", matchedCount === expectedDefs.length);
  wrapperElement.classList.toggle("group-disabled", !state.groupToggles[category]);
}

function renderTemplateChecklists() {
  renderSingleTemplateGroupChecklist({
    listElement: document.getElementById("templateChecklist"),
    badgeElement: document.getElementById("templateCountBadge"),
    wrapperElement: document.getElementById("schoolTemplatesGroupWrap"),
    expectedDefs: EXPECTED_SCHOOL_TEMPLATES,
    category: "school",
  });

  renderSingleTemplateGroupChecklist({
    listElement: document.getElementById("secretaryChecklist"),
    badgeElement: document.getElementById("secretaryCountBadge"),
    wrapperElement: document.getElementById("secretaryTemplatesGroupWrap"),
    expectedDefs: EXPECTED_SECRETARY_TEMPLATES,
    category: "secretary",
  });

  const extraWrapper = document.getElementById("extraTemplatesGroupWrap");
  const extraListElement = document.getElementById("extraChecklist");
  const extraBadgeElement = document.getElementById("extraCountBadge");
  const extras = Array.from(state.templates.values()).filter(
    (templateRecord) => templateRecord.category === "extra"
  );

  if (extras.length > 0) {
    extraWrapper.classList.remove("hidden");
    extraWrapper.classList.toggle("group-disabled", !state.groupToggles.extra);
    extraBadgeElement.textContent = `${extras.length} loaded`;
    extraBadgeElement.classList.add("all-ready");
    extraListElement.innerHTML = extras
      .map((item) =>
        buildTemplateChecklistItemHtml({
          id: item.id,
          label: item.name,
          title: `Click to preview ${item.name}`,
          isLoaded: true,
          isExtra: true,
          isActivePreview: state.preview.templateId === item.id,
        })
      )
      .join("");
  } else {
    extraWrapper.classList.add("hidden");
    extraListElement.innerHTML = "";
  }

  document.getElementById("clearTemplatesBtn").classList.toggle("hidden", state.templates.size === 0);
}

function buildContactsCellHtml(row) {
  const volunteer = cleanStr(row["Volunteer Name"]);
  const volunteerEmail = cleanStr(row["Volunteer Email"]);
  const comms = cleanStr(row["Comms Name"]);
  const commsEmail = cleanStr(row["Comms Email"]);
  const volunteerEmailHtml = volunteerEmail
    ? ` <span class="contact-email">${escapeHtml(volunteerEmail)}</span>`
    : "";
  const commsEmailHtml = commsEmail
    ? ` <span class="contact-email">${escapeHtml(commsEmail)}</span>`
    : "";
  return `
    <div class="mini-meta">
      <div><strong>Volunteer:</strong> ${escapeHtml(volunteer || "—")}${volunteerEmailHtml}</div>
      <div><strong>Comms:</strong> ${escapeHtml(comms || "—")}${commsEmailHtml}</div>
    </div>
  `;
}

function buildDateGridHtml(pairs) {
  return `
    <div class="date-grid">
      ${pairs
        .map(
          ([label, rawDateValue]) =>
            `<span>${escapeHtml(label)}</span><span>${escapeHtml(formatDateText(rawDateValue) || "—")}</span>`
        )
        .join("")}
    </div>
  `;
}

function buildIncentivesAndLinksCellHtml(row) {
  const bullets = formatIncentives(row["Incentives"]);
  const bulletCount = bullets ? bullets.split("\n").length : 0;
  const friendlyUrl = normalizeHttpUrl(row["Friendly URL"]);
  const driveUrl = normalizeHttpUrl(row["Google Drive Folder Link"]);

  const incentivesHtml =
    bulletCount > 0
      ? `<details class="incentive-details">
          <summary>${bulletCount} bulleted line${bulletCount === 1 ? "" : "s"}</summary>
          <div class="incentive-preview">${escapeHtml(bullets)}</div>
        </details>`
      : `<span class="mini-meta">No incentives</span>`;

  const friendlyBadge = friendlyUrl
    ? `<a class="mini-tag" href="${escapeHtml(friendlyUrl)}" target="_blank" rel="noopener noreferrer">Friendly URL ↗</a>`
    : `<span class="mini-tag missing">No URL</span>`;
  const driveBadge = driveUrl
    ? `<a class="mini-tag" href="${escapeHtml(driveUrl)}" target="_blank" rel="noopener noreferrer">Drive Folder ↗</a>`
    : `<span class="mini-tag missing">No Drive Link</span>`;

  return `${incentivesHtml}<div class="link-badges">${friendlyBadge}${driveBadge}</div>`;
}

function buildSchoolRowHtml(row, schoolIndex) {
  const schoolName = cleanStr(row["School Name"]);
  const modifiedColumnCount = row._modifiedCols ? row._modifiedCols.size : 0;
  const isPreviewing = state.preview.schoolIdx === schoolIndex;
  const editedBadge =
    modifiedColumnCount > 0
      ? `<span class="edited-row-pill" title="${modifiedColumnCount} inline override(s) applied">Edited (${modifiedColumnCount})</span>`
      : "";

  const emailScheduleHtml = buildDateGridHtml([
    ["Email 1 / Staff:", row["Save the Date"]],
    ["Email 2 (Kickoff):", row["Kickoff Date"]],
    ["Email 3 (Mid):", row["Mid Event"]],
    ["Email 4 (Last):", row["Last Chance"]],
  ]);
  const teacherScheduleHtml = buildDateGridHtml([
    ["Save Date:", row["Save the Date Teacher Date"]],
    ["Mid Event:", row["Mid Event Teacher Date"]],
    ["Last Chance:", row["Last Chance Teacher Date"]],
  ]);

  return `
    <tr data-school-row="${schoolIndex}" class="${isPreviewing ? "is-previewing-row" : ""}">
      <td>
        <div class="school-title-wrap">
          <span class="school-title">${escapeHtml(schoolName || "Unnamed School")}</span>
          ${editedBadge}
        </div>
      </td>
      <td>${buildContactsCellHtml(row)}</td>
      <td>${emailScheduleHtml}</td>
      <td>${teacherScheduleHtml}</td>
      <td>
        <span class="due-pill">${escapeHtml(formatDateText(row["Donations Due Date"]) || "—")}</span>
      </td>
      <td>${buildIncentivesAndLinksCellHtml(row)}</td>
      <td>
        <div class="school-row-actions">
          <button type="button" class="btn btn-ghost btn-sm open-school-preview-btn" data-idx="${schoolIndex}">
            Live Preview
          </button>
          <button type="button" class="btn btn-ghost btn-sm remove-school-row-btn" data-idx="${schoolIndex}" title="Remove ${escapeHtml(schoolName)} from batch">
            Remove
          </button>
        </div>
      </td>
    </tr>
  `;
}

function renderSchoolsTable() {
  const emptyStateElement = document.getElementById("emptyPreviewState");
  const wrapperElement = document.getElementById("schoolsTableWrap");
  const tableBodyElement = document.getElementById("schoolsTableBody");
  const selectedEntries = getSelectedSchoolEntries();

  if (selectedEntries.length === 0) {
    emptyStateElement.classList.remove("hidden");
    wrapperElement.classList.add("hidden");
    tableBodyElement.innerHTML = "";
    if (state.schools.length > 0) {
      emptyStateElement.innerHTML = `<p>Loaded <strong>${state.schools.length}</strong> school${state.schools.length === 1 ? "" : "s"}. Use the <strong>Search &amp; Add Schools to Batch</strong> bar above to pick the school(s) you want to work on.</p>`;
    } else {
      emptyStateElement.innerHTML = `<p>Upload your <strong>KHC tracker spreadsheet (<code>.xlsx</code>)</strong> above, then search and add schools to preview schedules and generate files.</p>`;
    }
    syncSelectedSchoolsCount();
    return;
  }

  emptyStateElement.classList.add("hidden");
  wrapperElement.classList.remove("hidden");
  tableBodyElement.innerHTML = selectedEntries
    .map(({ row, schoolIdx }) => buildSchoolRowHtml(row, schoolIdx))
    .join("");
  syncSelectedSchoolsCount();
}

function refreshSingleSchoolTableRow(schoolIndex) {
  const tableRowElement = document.querySelector(
    `#schoolsTableBody tr[data-school-row="${schoolIndex}"]`
  );
  if (!tableRowElement || !state.schools[schoolIndex]) return;
  const tempBody = document.createElement("tbody");
  tempBody.innerHTML = buildSchoolRowHtml(state.schools[schoolIndex], schoolIndex).trim();
  const replacementRowElement = tempBody.firstElementChild;
  if (replacementRowElement) tableRowElement.replaceWith(replacementRowElement);
}

function updatePreviewingRowHighlight() {
  document.querySelectorAll("#schoolsTableBody tr[data-school-row]").forEach((tableRowElement) => {
    const rowSchoolIndex = Number(tableRowElement.getAttribute("data-school-row"));
    tableRowElement.classList.toggle(
      "is-previewing-row",
      rowSchoolIndex === state.preview.schoolIdx
    );
  });
}

function syncSelectedSchoolsCount() {
  const selected = getSelectedSchoolIndices().length;
  const countElement = document.getElementById("selectedSchoolsCount");
  const unitElement = document.getElementById("selectedSchoolsUnit");
  const totalHintElement = document.getElementById("selectedSchoolsTotalHint");
  if (countElement) countElement.textContent = String(selected);
  if (unitElement) unitElement.textContent = selected === 1 ? "school" : "schools";
  if (totalHintElement) {
    totalHintElement.textContent =
      state.schools.length > 0 ? ` (of ${state.schools.length} loaded)` : "";
  }
  updateGenerateButtonState();
}

function updateGenerateButtonState() {
  const selectedCount = getSelectedSchoolIndices().length;
  const enabledTemplatesCount = getOrderedTemplates({ includeDisabledGroups: false }).length;
  const generateButton = document.getElementById("generateBtn");
  const label = document.getElementById("generateBtnLabel");

  generateButton.disabled =
    state.isGenerating || selectedCount === 0 || enabledTemplatesCount === 0;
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

function clearGeneratedOutputs() {
  state.generatedSchools = [];
  state.allZipBlob = null;
  const outputSectionElement = document.getElementById("outputSection");
  const folderBanner = document.getElementById("folderSaveBanner");
  const outputList = document.getElementById("outputSchoolsList");
  if (outputSectionElement) outputSectionElement.classList.add("hidden");
  if (folderBanner) folderBanner.classList.add("hidden");
  if (outputList) outputList.innerHTML = "";
}

function syncDefaultActionButtons() {
  const manifest = getDefaultManifest();
  const defaultTemplatesButton = document.getElementById("loadDefaultTemplatesBtn");

  if (defaultTemplatesButton) {
    const showTemplates =
      Boolean(manifest) &&
      (state.templates.size === 0 || state.defaults.templatesLoadedByUser) &&
      !state.defaults.loadingTemplates;
    defaultTemplatesButton.classList.toggle("hidden", !showTemplates);
  }
}

function renderExcelLoadStatus(fileName, selectedSheetName, schoolCount, missingCols) {
  document.getElementById("excelFileName").textContent = fileName;
  document.getElementById("excelMeta").textContent =
    `Sheet: "${selectedSheetName}" · ${schoolCount} school${schoolCount === 1 ? "" : "s"} found`;

  if (schoolCount === 0) {
    setStatusBanner(
      "excelStatus",
      "err",
      "No rows with a non-empty 'School Name' column were found."
    );
  } else if (missingCols.length > 0) {
    setStatusBanner(
      "excelStatus",
      "warn",
      `Loaded ${schoolCount} schools. Missing column(s): ${missingCols.join(", ")}`
    );
  } else {
    setStatusBanner(
      "excelStatus",
      "ok",
      `Loaded ${schoolCount} school${schoolCount === 1 ? "" : "s"} — all 14 core merge columns verified.`
    );
  }
}

function renderFileGroupListHtml(filesWithIndices, schoolOutputIndex) {
  return `
    <ul class="file-list">
      ${filesWithIndices
        .map(
          ({ file: generatedFile, fileIndex }) => `
          <li class="file-row">
            <div class="file-row-info">
              <span class="ext-badge ext-${escapeHtml(generatedFile.ext || "docx")}">${escapeHtml((generatedFile.ext || "docx").toUpperCase())}</span>
              <span class="file-row-name" title="${escapeHtml(generatedFile.relPath)}">${escapeHtml(generatedFile.name)}</span>
            </div>
            <div class="file-row-actions">
              <button type="button" class="btn btn-ghost btn-sm preview-generated-docx" data-sidx="${schoolOutputIndex}" data-fidx="${fileIndex}">
                Preview
              </button>
              <button type="button" class="btn btn-ghost btn-sm download-single-docx" data-sidx="${schoolOutputIndex}" data-fidx="${fileIndex}">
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
  const summaryElement = document.getElementById("outputSummaryText");
  const listElement = document.getElementById("outputSchoolsList");
  const saveFolderButton = document.getElementById("saveToFolderBtn");

  const totalFiles = state.generatedSchools.reduce(
    (sum, generatedSchool) => sum + generatedSchool.files.length,
    0
  );
  const docxCount = state.generatedSchools.reduce(
    (sum, generatedSchool) =>
      sum + generatedSchool.files.filter((generatedFile) => generatedFile.ext !== "pdf").length,
    0
  );
  const pdfCount = totalFiles - docxCount;

  const breakdownParts = [];
  if (docxCount > 0) breakdownParts.push(`${docxCount} Word (.docx)`);
  if (pdfCount > 0) breakdownParts.push(`${pdfCount} PDF (.pdf)`);

  summaryElement.textContent = `Generated ${totalFiles} file${totalFiles === 1 ? "" : "s"} (${breakdownParts.join(" + ")}) organized into ${state.generatedSchools.length} school folder${state.generatedSchools.length === 1 ? "" : "s"}.`;

  if (typeof window.showDirectoryPicker === "function") {
    saveFolderButton.classList.remove("hidden");
  }

  listElement.innerHTML = state.generatedSchools
    .map((generatedSchool, schoolOutputIndex) => {
      const indexedFiles = generatedSchool.files.map((generatedFile, fileIndex) => ({
        file: generatedFile,
        fileIndex,
      }));
      const rootFiles = indexedFiles.filter(({ file: generatedFile }) => !generatedFile.subfolder);
      const secretaryFiles = indexedFiles.filter(
        ({ file: generatedFile }) => generatedFile.subfolder === "Secretary Emails"
      );

      return `
        <div class="school-output-card">
          <div class="school-output-header">
            <div class="school-output-title">
              <span class="folder-icon" aria-hidden="true">📁</span>
              <span>${escapeHtml(generatedSchool.folderName)}</span>
              <span class="count-pill">${generatedSchool.files.length} files</span>
            </div>
            <button type="button" class="btn btn-secondary btn-sm download-school-zip" data-sidx="${schoolOutputIndex}">
              Download School .zip
            </button>
          </div>

          ${rootFiles.length > 0 ? renderFileGroupListHtml(rootFiles, schoolOutputIndex) : ""}

          ${
            secretaryFiles.length > 0
              ? `
              <div class="subfolder-output-block">
                <div class="subfolder-output-header">
                  <span class="folder-icon" aria-hidden="true">📂</span>
                  <span>Secretary Emails/</span>
                  <span class="count-pill">${secretaryFiles.length} files</span>
                </div>
                ${renderFileGroupListHtml(secretaryFiles, schoolOutputIndex)}
              </div>
            `
              : ""
          }
        </div>
      `;
    })
    .join("");
}
