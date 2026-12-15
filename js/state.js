/* KHC Communication Merge Studio — Application State, Template Catalog & Output Path Specs */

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

function resolveOutputFileSpec(tmpl, row, mergeInfo, folderOverride = null, usedRelPathsLower = null) {
  const safeSchool = (mergeInfo && mergeInfo.safeSchoolName) || "Template Preview";
  const folderName = folderOverride || safeSchool;
  const cleanTmplName = String(tmpl.name || "").replace(/\\/g, "/").split("/").pop();

  let rawOutputName = cleanTmplName
    .replace(/SCHOOL/g, () => safeSchool)
    .replace(/TEMPLATE/g, () => safeSchool);

  if (tmpl.dateCol && row) {
    const fileDate = formatDateFilename(row[tmpl.dateCol]);
    if (fileDate) {
      rawOutputName = rawOutputName.replace(/Mth00/g, fileDate).replace(/Mon00/g, fileDate);
    }
  }

  const subfolder = tmpl.category === "secretary" ? "Secretary Emails" : "";
  let outputName = sanitizeFilename(rawOutputName) || "Document.docx";
  if (usedRelPathsLower) {
    outputName = allocateUniqueOutputName(outputName, subfolder, usedRelPathsLower);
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

function allocateUniqueOutputName(outputName, subfolder, usedRelPathsLower) {
  const makeRel = (name) => (subfolder ? `${subfolder}/${name}` : name);
  if (!usedRelPathsLower) return outputName;

  let candidate = outputName;
  let suffix = 2;
  const extMatch = outputName.match(/^([\s\S]*?)(\.[^.]+)$/);
  const stem = extMatch ? extMatch[1] : outputName;
  const ext = extMatch ? extMatch[2] : "";

  while (usedRelPathsLower.has(makeRel(candidate).toLowerCase())) {
    candidate = `${stem} (${suffix})${ext}`;
    suffix++;
  }
  usedRelPathsLower.add(makeRel(candidate).toLowerCase());
  return candidate;
}
