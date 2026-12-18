/* KHC Communication Merge Studio — Application State, Template Catalog & Output Path Specs */

const EXPECTED_SCHOOL_TEMPLATES = [
  {
    name: "SCHOOL - Email 1 - Mth00.docx",
    dateCol: "Save the Date",
    fallbackDateCol: null,
    sentCols: ["Save the Date Sent", "Email #4: Save the Date"],
    defaultRecipientRole: "comms",
    fyPattern: null,
  },
  {
    name: "SCHOOL - Email 2 - Mth00.docx",
    dateCol: "Kickoff Date",
    fallbackDateCol: null,
    sentCols: ["Kickoff Sent", "Email #5: Kickoff"],
    defaultRecipientRole: "comms",
    fyPattern: null,
  },
  {
    name: "SCHOOL - Email 3 - Mth00.docx",
    dateCol: "Mid Event",
    fallbackDateCol: null,
    sentCols: ["Mid Event Sent", "Email #6: Mid Event"],
    defaultRecipientRole: "comms",
    fyPattern: null,
  },
  {
    name: "SCHOOL - Email 4 - Mth00.docx",
    dateCol: "Last Chance",
    fallbackDateCol: null,
    sentCols: ["Last Chance Sent", "Email #7: Last Chance"],
    defaultRecipientRole: "comms",
    fyPattern: null,
  },
  {
    name: "SCHOOL - Staff Email - Mon00.docx",
    dateCol: "Save the Date",
    fallbackDateCol: "Staff Email Date",
    sentCols: ["Staff Email Sent", "Email #2: Staff"],
    defaultRecipientRole: "comms",
    fyPattern: null,
  },
  {
    name: "SCHOOL - FY27 Social Media.docx",
    dateCol: null,
    fallbackDateCol: null,
    sentCols: [],
    defaultRecipientRole: "comms",
    fyPattern: /^SCHOOL\s*-\s*FY\d{2}\s+Social Media\.docx$/i,
  },
];

const EXPECTED_SECRETARY_TEMPLATES = [
  {
    name: "1 TEMPLATE - FY27 Communication Plan.docx",
    dateCol: "Date: Comms Plan",
    fallbackDateCol: null,
    sentCols: ["Plan Sent", "Email #1: Comms Plan"],
    defaultRecipientRole: "comms",
    fyPattern: /^1\s+TEMPLATE\s*-\s*FY\d{2}\s+Communication Plan\.docx$/i,
  },
  {
    name: "2 TEMPLATE - FY27 Staff.docx",
    dateCol: "Staff Email Date",
    fallbackDateCol: "Save the Date",
    sentCols: ["Staff Email Sent", "Email #2: Staff"],
    defaultRecipientRole: "comms",
    fyPattern: /^2\s+TEMPLATE\s*-\s*FY\d{2}\s+Staff\.docx$/i,
  },
  {
    name: "3 TEMPLATE - AHA Led Kickoff Reminder.docx",
    dateCol: "Date: AHA Led Kickoff Reminder",
    fallbackDateCol: "Kickoff Date",
    sentCols: ["Kickoff Sent", "Email #3: Kickoff Reminder"],
    defaultRecipientRole: "volunteer",
    fyPattern: /^3\s+TEMPLATE\s*-\s*(?:FY\d{2}\s+)?AHA Led Kickoff Reminder\.docx$/i,
  },
  {
    name: "3 TEMPLATE - School Led Kickoff Reminder.docx",
    dateCol: "Date: School Led Kickoff Reminder",
    fallbackDateCol: "Kickoff Date",
    sentCols: ["Kickoff Sent", "Email #3: Kickoff Reminder"],
    defaultRecipientRole: "volunteer",
    fyPattern: /^3\s+TEMPLATE\s*-\s*(?:FY\d{2}\s+)?School Led Kickoff Reminder\.docx$/i,
  },
  {
    name: "4 TEMPLATE - FY27 Save the Date.docx",
    dateCol: "Save the Date",
    fallbackDateCol: null,
    sentCols: ["Save the Date Sent", "Email #4: Save the Date"],
    defaultRecipientRole: "comms",
    fyPattern: /^4\s+TEMPLATE\s*-\s*FY\d{2}\s+Save the Date\.docx$/i,
  },
  {
    name: "5 TEMPLATE - FY27 Kickoff.docx",
    dateCol: "Kickoff Date",
    fallbackDateCol: null,
    sentCols: ["Kickoff Sent", "Email #5: Kickoff"],
    defaultRecipientRole: "comms",
    fyPattern: /^5\s+TEMPLATE\s*-\s*FY\d{2}\s+Kickoff\.docx$/i,
  },
  {
    name: "6 TEMPLATE - FY27 Mid Event.docx",
    dateCol: "Mid Event",
    fallbackDateCol: null,
    sentCols: ["Mid Event Sent", "Email #6: Mid Event"],
    defaultRecipientRole: "comms",
    fyPattern: /^6\s+TEMPLATE\s*-\s*FY\d{2}\s+Mid Event\.docx$/i,
  },
  {
    name: "7 TEMPLATE - FY27 Last Chance.docx",
    dateCol: "Last Chance",
    fallbackDateCol: null,
    sentCols: ["Last Chance Sent", "Email #7: Last Chance"],
    defaultRecipientRole: "comms",
    fyPattern: /^\d+\s+TEMPLATE\s*-\s*FY\d{2}\s+Last Chance\.docx$/i,
  },
  {
    name: "8 TEMPLATE - FY27 Final Social Media Reminder.docx",
    dateCol: "Final Social Media",
    fallbackDateCol: null,
    sentCols: ["Final Social Media Sent", "Email #8: Thanks & Social"],
    defaultRecipientRole: "comms",
    fyPattern: /^\d+\s+TEMPLATE\s*-\s*FY\d{2}\s+Final Social Media Reminder\.docx$/i,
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
  templates: new Map(), // Map<templateId, { id, name, buf, category, dateCol, placeholders, hyperlinkFlags, cachePromise }>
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
    schoolIdx: -1,
    templateId: "",
    editorOpen: true,
    fitWidth: true,
    renderSeq: 0,
    debounceTimer: null,
    lastRenderedTemplateId: "",
    activeBlobUrls: [],
  },
  schoolPicker: {
    query: "",
    activeIndex: -1,
    isOpen: false,
    selectedOrder: [],
  },
  outlookQueue: {
    mode: "draft", // "draft" | "schedule"
    defaultSendTime: "08:00",
    ccVolunteer: false,
    selectedTemplateIds: new Set(),
    initializedTemplateIds: new Set(),
    userOverrides: new Map(), // Map<`${schoolIdx}::${templateId}`, { selected, to, cc, subject, sendDate, sendTime }>
    items: [],
    buildSeq: 0,
    rebuildTimer: null,
    isBuilding: false,
    previewItemId: "",
  },
  defaults: {
    templatesLoadedByUser: false,
    templatesAreDefault: false,
    loadingTemplates: false,
  },
  hooks: {
    onSchoolMutated: null,
  },
};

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

  for (const expectedTemplate of expectedDefs) {
    const match = loadedItems.find(
      (loadedTemplate) =>
        !usedIds.has(loadedTemplate.id) &&
        (loadedTemplate.name.toLowerCase() === expectedTemplate.name.toLowerCase() ||
          (expectedTemplate.fyPattern && expectedTemplate.fyPattern.test(loadedTemplate.name)))
    );
    if (match) {
      usedIds.add(match.id);
    }
    slots.push({ expected: expectedTemplate, matched: match || null });
  }

  const unmatchedLoaded = loadedItems.filter((loadedTemplate) => !usedIds.has(loadedTemplate.id));
  return { slots, unmatchedLoaded };
}

const FALLBACK_TEMPLATE_RULES = [
  {
    pattern: /communication\s*plan|comms\s*plan/i,
    dateCol: "Date: Comms Plan",
    fallbackDateCol: null,
    sentCols: ["Plan Sent", "Email #1: Comms Plan"],
    role: "comms",
  },
  {
    pattern: /aha\s*led\s*kickoff\s*reminder/i,
    dateCol: "Date: AHA Led Kickoff Reminder",
    fallbackDateCol: "Kickoff Date",
    sentCols: ["Kickoff Sent", "Email #3: Kickoff Reminder"],
    role: "volunteer",
  },
  {
    pattern: /school\s*led\s*kickoff\s*reminder/i,
    dateCol: "Date: School Led Kickoff Reminder",
    fallbackDateCol: "Kickoff Date",
    sentCols: ["Kickoff Sent", "Email #3: Kickoff Reminder"],
    role: "volunteer",
  },
  {
    pattern: /kickoff\s*reminder/i,
    dateCol: "Kickoff Date",
    fallbackDateCol: null,
    sentCols: ["Kickoff Sent", "Email #3: Kickoff Reminder"],
    role: "volunteer",
  },
  {
    pattern: /^\d+\s*template.*staff/i,
    dateCol: "Staff Email Date",
    fallbackDateCol: "Save the Date",
    sentCols: ["Staff Email Sent", "Email #2: Staff"],
    role: "comms",
  },
  {
    pattern: /staff\s*email|\bstaff\b/i,
    dateCol: "Save the Date",
    fallbackDateCol: "Staff Email Date",
    sentCols: ["Staff Email Sent", "Email #2: Staff"],
    role: "comms",
  },
  {
    pattern: /final\s*social\s*media|thanks.*social\s*media/i,
    dateCol: "Final Social Media",
    fallbackDateCol: null,
    sentCols: ["Final Social Media Sent", "Email #8: Thanks & Social"],
    role: "comms",
  },
  {
    pattern: /save\s*the\s*date|email\s*1\b/i,
    dateCol: "Save the Date",
    fallbackDateCol: null,
    sentCols: ["Save the Date Sent", "Email #4: Save the Date"],
    role: "comms",
  },
  {
    pattern: /last\s*chance|email\s*4\b/i,
    dateCol: "Last Chance",
    fallbackDateCol: null,
    sentCols: ["Last Chance Sent", "Email #7: Last Chance"],
    role: "comms",
  },
  {
    pattern: /mid\s*event|email\s*3\b/i,
    dateCol: "Mid Event",
    fallbackDateCol: null,
    sentCols: ["Mid Event Sent", "Email #6: Mid Event"],
    role: "comms",
  },
  {
    pattern: /kickoff|email\s*2\b/i,
    dateCol: "Kickoff Date",
    fallbackDateCol: null,
    sentCols: ["Kickoff Sent", "Email #5: Kickoff"],
    role: "comms",
  },
];

function resolveTemplateRule(fileName) {
  const name = String(fileName || "");
  const catalogMatch =
    findExpectedDef(EXPECTED_SCHOOL_TEMPLATES, name) ||
    findExpectedDef(EXPECTED_SECRETARY_TEMPLATES, name);
  if (catalogMatch) {
    return {
      dateCol: catalogMatch.dateCol || null,
      fallbackDateCol: catalogMatch.fallbackDateCol || null,
      sentCols: Array.isArray(catalogMatch.sentCols) ? catalogMatch.sentCols : [],
      role: catalogMatch.defaultRecipientRole || "comms",
    };
  }

  const fallback = FALLBACK_TEMPLATE_RULES.find((rule) => rule.pattern.test(name));
  if (fallback) {
    return {
      dateCol: fallback.dateCol,
      fallbackDateCol: fallback.fallbackDateCol,
      sentCols: fallback.sentCols,
      role: fallback.role,
    };
  }

  return {
    dateCol: null,
    fallbackDateCol: null,
    sentCols: [],
    role: "comms",
  };
}

function inferDateColumnForTemplate(fileName) {
  return resolveTemplateRule(fileName).dateCol;
}

function classifyTemplate(fileName, relativePath = "", forcedCategory = null) {
  if (forcedCategory === "secretary" || forcedCategory === "school") {
    return forcedCategory;
  }

  const normalizedPath = String(relativePath || "").replace(/\\/g, "/").toLowerCase();
  const pathSegments = normalizedPath.split("/").slice(0, -1);

  if (pathSegments.some((pathSegment) => pathSegment.includes("secretary"))) {
    return "secretary";
  }
  if (pathSegments.some((pathSegment) => pathSegment === "templates")) {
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

function resolveOutputFileSpec(
  templateRecord,
  row,
  mergeInfo,
  folderOverride = null,
  usedRelativePathsLower = null
) {
  const safeSchool = (mergeInfo && mergeInfo.safeSchoolName) || "Template Preview";
  const folderName = folderOverride || safeSchool;
  const cleanTemplateName = String(templateRecord.name || "").replace(/\\/g, "/").split("/").pop();

  let rawOutputName = cleanTemplateName
    .replace(/SCHOOL/g, () => safeSchool)
    .replace(/TEMPLATE/g, () => safeSchool);

  if (templateRecord.dateCol && row) {
    const fileDate = formatDateFilename(row[templateRecord.dateCol]);
    if (fileDate) {
      rawOutputName = rawOutputName.replace(/Mth00/g, fileDate).replace(/Mon00/g, fileDate);
    }
  }

  const subfolder = templateRecord.category === "secretary" ? "Secretary Emails" : "";
  let outputName = sanitizeFilename(rawOutputName) || "Document.docx";
  if (usedRelativePathsLower) {
    outputName = allocateUniqueOutputName(outputName, subfolder, usedRelativePathsLower);
  }

  const pdfOutputName = /\.docx$/i.test(outputName)
    ? outputName.replace(/\.docx$/i, ".pdf")
    : `${outputName}.pdf`;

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
    return [...slots.filter((slot) => slot.matched).map((slot) => slot.matched), ...unmatchedLoaded];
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

function allocateUniqueKey(
  base,
  usedSet,
  formatCandidate = (baseName, suffix) => `${baseName} (${suffix})`,
  toKey = (candidateValue) => String(candidateValue).toLowerCase()
) {
  let candidate = base;
  let suffix = 2;
  while (usedSet.has(toKey(candidate))) {
    candidate = formatCandidate(base, suffix);
    suffix++;
  }
  usedSet.add(toKey(candidate));
  return candidate;
}

function allocateUniqueFolderName(baseFolder, usedFoldersLower) {
  return allocateUniqueKey(baseFolder || "School", usedFoldersLower);
}

function allocateUniqueOutputName(outputName, subfolder, usedRelativePathsLower) {
  if (!usedRelativePathsLower) return outputName;
  const extensionMatch = outputName.match(/^([\s\S]*?)(\.[^.]+)$/);
  const stem = extensionMatch ? extensionMatch[1] : outputName;
  const fileExtension = extensionMatch ? extensionMatch[2] : "";
  return allocateUniqueKey(
    outputName,
    usedRelativePathsLower,
    (_base, suffix) => `${stem} (${suffix})${fileExtension}`,
    (name) => (subfolder ? `${subfolder}/${name}` : name).toLowerCase()
  );
}

function getSelectedSchoolIndices() {
  if (!Array.isArray(state.schools) || state.schools.length === 0) return [];
  const seen = new Set();
  const ordered = [];

  for (const schoolIndex of state.schoolPicker.selectedOrder) {
    if (
      Number.isInteger(schoolIndex) &&
      schoolIndex >= 0 &&
      schoolIndex < state.schools.length &&
      state.schools[schoolIndex]._selected &&
      !seen.has(schoolIndex)
    ) {
      seen.add(schoolIndex);
      ordered.push(schoolIndex);
    }
  }

  for (let i = 0; i < state.schools.length; i++) {
    if (state.schools[i] && state.schools[i]._selected && !seen.has(i)) {
      seen.add(i);
      ordered.push(i);
    }
  }

  return ordered;
}

function getSelectedSchoolEntries() {
  return getSelectedSchoolIndices().map((schoolIndex) => ({
    row: state.schools[schoolIndex],
    schoolIdx: schoolIndex,
  }));
}

function getActivePreviewSchool() {
  const schoolIndex = state.preview.schoolIdx;
  if (!Number.isInteger(schoolIndex) || schoolIndex < 0 || schoolIndex >= state.schools.length) {
    return null;
  }
  const row = state.schools[schoolIndex];
  return row && row._selected ? row : null;
}
