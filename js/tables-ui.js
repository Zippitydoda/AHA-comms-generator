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
    ? `data-template-id="${escapeHtml(id)}" role="button" tabindex="0"`
    : "";
  const icon = isExtra ? "+" : isLoaded ? "✓" : "•";

  return `
      <li class="${classes}"
          ${interactiveAttrs}
          title="${escapeHtml(title)}">
        <span class="check-dot">${icon}</span>
        <span class="t-name">${escapeHtml(label)}</span>
      </li>
    `;
}

function renderSingleTemplateGroupChecklist({
  listEl,
  badgeEl,
  wrapEl,
  expectedDefs,
  category,
}) {
  const loadedInCat = Array.from(state.templates.values()).filter((t) => t.category === category);
  const { slots, unmatchedLoaded } = matchTemplatesAgainstExpected(loadedInCat, expectedDefs);
  const htmlItems = [];
  let matchedCount = 0;

  for (const { expected: exp, matched: found } of slots) {
    if (found) matchedCount++;
    const displaySource = found ? found.name : exp.name;
    htmlItems.push(
      buildTemplateChecklistItemHtml({
        id: found ? found.id : "",
        label: formatChecklistShortLabel(displaySource),
        title: found ? `Click to preview ${found.name}` : exp.name,
        isLoaded: Boolean(found),
        isExtra: false,
        isActivePreview: Boolean(found && state.preview.templateId === found.id),
      })
    );
  }

  for (const extraInCat of unmatchedLoaded) {
    htmlItems.push(
      buildTemplateChecklistItemHtml({
        id: extraInCat.id,
        label: formatChecklistShortLabel(extraInCat.name),
        title: `Click to preview ${extraInCat.name}`,
        isLoaded: true,
        isExtra: true,
        isActivePreview: state.preview.templateId === extraInCat.id,
      })
    );
  }

  listEl.innerHTML = htmlItems.join("");
  badgeEl.textContent = `${matchedCount} / ${expectedDefs.length} ready`;
  badgeEl.classList.toggle("all-ready", matchedCount === expectedDefs.length);
  wrapEl.classList.toggle("group-disabled", !state.groupToggles[category]);
}

function renderTemplateChecklists() {
  renderSingleTemplateGroupChecklist({
    listEl: document.getElementById("templateChecklist"),
    badgeEl: document.getElementById("templateCountBadge"),
    wrapEl: document.getElementById("schoolTemplatesGroupWrap"),
    expectedDefs: EXPECTED_SCHOOL_TEMPLATES,
    category: "school",
  });

  renderSingleTemplateGroupChecklist({
    listEl: document.getElementById("secretaryChecklist"),
    badgeEl: document.getElementById("secretaryCountBadge"),
    wrapEl: document.getElementById("secretaryTemplatesGroupWrap"),
    expectedDefs: EXPECTED_SECRETARY_TEMPLATES,
    category: "secretary",
  });

  const extraWrap = document.getElementById("extraTemplatesGroupWrap");
  const extraList = document.getElementById("extraChecklist");
  const extraBadge = document.getElementById("extraCountBadge");
  const extras = Array.from(state.templates.values()).filter((t) => t.category === "extra");

  if (extras.length > 0) {
    extraWrap.classList.remove("hidden");
    extraWrap.classList.toggle("group-disabled", !state.groupToggles.extra);
    extraBadge.textContent = `${extras.length} loaded`;
    extraBadge.classList.add("all-ready");
    extraList.innerHTML = extras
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
    extraWrap.classList.add("hidden");
    extraList.innerHTML = "";
  }

  document.getElementById("clearTemplatesBtn").classList.toggle("hidden", state.templates.size === 0);
}

function buildContactsCellHtml(row) {
  const volunteer = cleanStr(row["Volunteer Name"]);
  const volunteerEmail = cleanStr(row["Volunteer Email"]);
  const comms = cleanStr(row["Comms Name"]);
  const commsEmail = cleanStr(row["Comms Email"]);
  const vEmailHtml = volunteerEmail
    ? ` <span class="contact-email">${escapeHtml(volunteerEmail)}</span>`
    : "";
  const cEmailHtml = commsEmail
    ? ` <span class="contact-email">${escapeHtml(commsEmail)}</span>`
    : "";
  return `
    <div class="mini-meta">
      <div><strong>Volunteer:</strong> ${escapeHtml(volunteer || "—")}${vEmailHtml}</div>
      <div><strong>Comms:</strong> ${escapeHtml(comms || "—")}${cEmailHtml}</div>
    </div>
  `;
}

function buildDateGridHtml(pairs) {
  return `
    <div class="date-grid">
      ${pairs
        .map(
          ([label, rawVal]) =>
            `<span>${escapeHtml(label)}</span><span>${escapeHtml(formatDateText(rawVal) || "—")}</span>`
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

function buildSchoolRowHtml(row, idx) {
  const schoolName = cleanStr(row["School Name"]);
  const modCount = row._modifiedCols ? row._modifiedCols.size : 0;
  const isPreviewing = state.preview.schoolIdx === idx;
  const editedBadge =
    modCount > 0
      ? `<span class="edited-row-pill" title="${modCount} inline override(s) applied">Edited (${modCount})</span>`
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
    <tr data-school-row="${idx}" class="${isPreviewing ? "is-previewing-row" : ""}">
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
          <button type="button" class="btn btn-ghost btn-sm open-school-preview-btn" data-idx="${idx}">
            Live Preview
          </button>
          <button type="button" class="btn btn-ghost btn-sm remove-school-row-btn" data-idx="${idx}" title="Remove ${escapeHtml(schoolName)} from batch">
            Remove
          </button>
        </div>
      </td>
    </tr>
  `;
}

function renderSchoolsTable() {
  const emptyEl = document.getElementById("emptyPreviewState");
  const wrapEl = document.getElementById("schoolsTableWrap");
  const tbody = document.getElementById("schoolsTableBody");
  const selectedEntries = getSelectedSchoolEntries();

  if (selectedEntries.length === 0) {
    emptyEl.classList.remove("hidden");
    wrapEl.classList.add("hidden");
    tbody.innerHTML = "";
    if (state.schools.length > 0) {
      emptyEl.innerHTML = `<p>Loaded <strong>${state.schools.length}</strong> school${state.schools.length === 1 ? "" : "s"}. Use the <strong>Search &amp; Add Schools to Batch</strong> bar above to pick the school(s) you want to work on.</p>`;
    } else {
      emptyEl.innerHTML = `<p>Upload your <strong>KHC tracker spreadsheet (<code>.xlsx</code>)</strong> above, then search and add schools to preview schedules and generate files.</p>`;
    }
    syncSelectedSchoolsCount();
    return;
  }

  emptyEl.classList.add("hidden");
  wrapEl.classList.remove("hidden");
  tbody.innerHTML = selectedEntries.map(({ row, schoolIdx }) => buildSchoolRowHtml(row, schoolIdx)).join("");
  syncSelectedSchoolsCount();
}

function refreshSingleSchoolTableRow(idx) {
  const tr = document.querySelector(`#schoolsTableBody tr[data-school-row="${idx}"]`);
  if (!tr || !state.schools[idx]) return;
  const temp = document.createElement("tbody");
  temp.innerHTML = buildSchoolRowHtml(state.schools[idx], idx).trim();
  const nextTr = temp.firstElementChild;
  if (nextTr) tr.replaceWith(nextTr);
}

function updatePreviewingRowHighlight() {
  document.querySelectorAll("#schoolsTableBody tr[data-school-row]").forEach((tr) => {
    const rIdx = Number(tr.getAttribute("data-school-row"));
    tr.classList.toggle("is-previewing-row", rIdx === state.preview.schoolIdx);
  });
}

function syncSelectedSchoolsCount() {
  const selected = getSelectedSchoolIndices().length;
  const countEl = document.getElementById("selectedSchoolsCount");
  const unitEl = document.getElementById("selectedSchoolsUnit");
  const hintEl = document.getElementById("selectedSchoolsTotalHint");
  if (countEl) countEl.textContent = String(selected);
  if (unitEl) unitEl.textContent = selected === 1 ? "school" : "schools";
  if (hintEl) {
    hintEl.textContent =
      state.schools.length > 0 ? ` (of ${state.schools.length} loaded)` : "";
  }
  updateGenerateButtonState();
}

function updateGenerateButtonState() {
  const selectedCount = getSelectedSchoolIndices().length;
  const enabledTemplatesCount = getOrderedTemplates({ includeDisabledGroups: false }).length;
  const btn = document.getElementById("generateBtn");
  const label = document.getElementById("generateBtnLabel");

  btn.disabled = state.isGenerating || selectedCount === 0 || enabledTemplatesCount === 0;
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
  const outputSec = document.getElementById("outputSection");
  const folderBanner = document.getElementById("folderSaveBanner");
  const outputList = document.getElementById("outputSchoolsList");
  if (outputSec) outputSec.classList.add("hidden");
  if (folderBanner) folderBanner.classList.add("hidden");
  if (outputList) outputList.innerHTML = "";
}

function syncDefaultActionButtons() {
  const manifest = getDefaultManifest();
  const templatesBtn = document.getElementById("loadDefaultTemplatesBtn");

  if (templatesBtn) {
    const showTemplates =
      Boolean(manifest) &&
      (state.templates.size === 0 || state.defaults.templatesLoadedByUser) &&
      !state.defaults.loadingTemplates;
    templatesBtn.classList.toggle("hidden", !showTemplates);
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

function renderFileGroupListHtml(filesWithIndices, sIdx) {
  return `
    <ul class="file-list">
      ${filesWithIndices
        .map(
          ({ f, fIdx }) => `
          <li class="file-row">
            <div class="file-row-info">
              <span class="ext-badge ext-${escapeHtml(f.ext || "docx")}">${escapeHtml((f.ext || "docx").toUpperCase())}</span>
              <span class="file-row-name" title="${escapeHtml(f.relPath)}">${escapeHtml(f.name)}</span>
            </div>
            <div class="file-row-actions">
              <button type="button" class="btn btn-ghost btn-sm preview-generated-docx" data-sidx="${sIdx}" data-fidx="${fIdx}">
                Preview
              </button>
              <button type="button" class="btn btn-ghost btn-sm download-single-docx" data-sidx="${sIdx}" data-fidx="${fIdx}">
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
  const summaryEl = document.getElementById("outputSummaryText");
  const listEl = document.getElementById("outputSchoolsList");
  const saveFolderBtn = document.getElementById("saveToFolderBtn");

  const totalFiles = state.generatedSchools.reduce((sum, s) => sum + s.files.length, 0);
  const docxCount = state.generatedSchools.reduce(
    (sum, s) => sum + s.files.filter((f) => f.ext !== "pdf").length,
    0
  );
  const pdfCount = totalFiles - docxCount;

  const breakdownParts = [];
  if (docxCount > 0) breakdownParts.push(`${docxCount} Word (.docx)`);
  if (pdfCount > 0) breakdownParts.push(`${pdfCount} PDF (.pdf)`);

  summaryEl.textContent = `Generated ${totalFiles} file${totalFiles === 1 ? "" : "s"} (${breakdownParts.join(" + ")}) organized into ${state.generatedSchools.length} school folder${state.generatedSchools.length === 1 ? "" : "s"}.`;

  if (typeof window.showDirectoryPicker === "function") {
    saveFolderBtn.classList.remove("hidden");
  }

  listEl.innerHTML = state.generatedSchools
    .map((school, sIdx) => {
      const indexedFiles = school.files.map((f, fIdx) => ({ f, fIdx }));
      const rootFiles = indexedFiles.filter(({ f }) => !f.subfolder);
      const secFiles = indexedFiles.filter(({ f }) => f.subfolder === "Secretary Emails");

      return `
        <div class="school-output-card">
          <div class="school-output-header">
            <div class="school-output-title">
              <span class="folder-icon" aria-hidden="true">📁</span>
              <span>${escapeHtml(school.folderName)}</span>
              <span class="count-pill">${school.files.length} files</span>
            </div>
            <button type="button" class="btn btn-secondary btn-sm download-school-zip" data-sidx="${sIdx}">
              Download School .zip
            </button>
          </div>

          ${rootFiles.length > 0 ? renderFileGroupListHtml(rootFiles, sIdx) : ""}

          ${
            secFiles.length > 0
              ? `
              <div class="subfolder-output-block">
                <div class="subfolder-output-header">
                  <span class="folder-icon" aria-hidden="true">📂</span>
                  <span>Secretary Emails/</span>
                  <span class="count-pill">${secFiles.length} files</span>
                </div>
                ${renderFileGroupListHtml(secFiles, sIdx)}
              </div>
            `
              : ""
          }
        </div>
      `;
    })
    .join("");
}
