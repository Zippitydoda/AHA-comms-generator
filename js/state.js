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
    dateCol: null,
    fallbackDateCol: "Date: Comms Plan",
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
    name: "7 TEMPLATE - FY27 Final Social Media Reminder.docx",
    dateCol: "Final Social Media",
    fallbackDateCol: null,
    sentCols: ["Final Social Media Sent", "Email #8: Thanks & Social"],
    defaultRecipientRole: "comms",
    fyPattern: /^\d+\s+TEMPLATE\s*-\s*FY\d{2}\s+Final Social Media Reminder\.docx$/i,
  },
  {
    name: "8 TEMPLATE - FY27 Last Chance.docx",
    dateCol: "Last Chance",
    fallbackDateCol: null,
    sentCols: ["Last Chance Sent", "Email #7: Last Chance"],
    defaultRecipientRole: "comms",
    fyPattern: /^\d+\s+TEMPLATE\s*-\s*FY\d{2}\s+Last Chance\.docx$/i,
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
    excelLoadedByUser: false,
    templatesLoadedByUser: false,
    excelIsDefault: false,
    templatesAreDefault: false,
    loadingExcel: false,
    loadingTemplates: false,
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

  if (/aha\s*led\s*kickoff\s*reminder/i.test(fileName)) return "Date: AHA Led Kickoff Reminder";
  if (/school\s*led\s*kickoff\s*reminder/i.test(fileName)) return "Date: School Led Kickoff Reminder";
  if (/final\s*social\s*media|thanks.*social\s*media/i.test(fileName)) return "Final Social Media";
  if (/communication\s*plan|comms\s*plan/i.test(fileName)) return "Date: Comms Plan";
  if (/^\d+\s*template.*staff/i.test(fileName)) return "Staff Email Date";
  if (/email\s*1/i.test(fileName) || /save\s*the\s*date/i.test(fileName) || /staff\s*email/i.test(fileName)) {
    return "Save the Date";
  }
  if (/email\s*2/i.test(fileName) || /kickoff/i.test(fileName)) return "Kickoff Date";
  if (/email\s*3/i.test(fileName) || /mid\s*event/i.test(fileName)) return "Mid Event";
  if (/email\s*4/i.test(fileName) || /last\s*chance/i.test(fileName)) return "Last Chance";
  return null;
}

function lookupRowValueByHeaders(row, headerCandidates) {
  if (!row || !headerCandidates || headerCandidates.length === 0) {
    return { col: null, value: null };
  }
  const byNorm = new Map();
  for (const key of Object.keys(row)) {
    if (!key || key.startsWith("_")) continue;
    const norm = normalizeMergeKey(key);
    if (norm && !byNorm.has(norm)) byNorm.set(norm, key);
  }
  for (const candidate of headerCandidates) {
    if (!candidate) continue;
    if (candidate in row) {
      return { col: candidate, value: row[candidate] };
    }
    const matchedKey = byNorm.get(normalizeMergeKey(candidate));
    if (matchedKey) {
      return { col: matchedKey, value: row[matchedKey] };
    }
  }
  return { col: null, value: null };
}

function inferEmailRuleForTemplate(fileName) {
  const name = String(fileName || "");
  if (/communication\s*plan|comms\s*plan/i.test(name)) {
    return {
      dateCol: "Date: Comms Plan",
      fallbackDateCol: null,
      sentCols: ["Plan Sent", "Email #1: Comms Plan"],
      role: "comms",
    };
  }
  if (/staff/i.test(name)) {
    return {
      dateCol: /school\s*-/i.test(name) ? "Save the Date" : "Staff Email Date",
      fallbackDateCol: /school\s*-/i.test(name) ? "Staff Email Date" : "Save the Date",
      sentCols: ["Staff Email Sent", "Email #2: Staff"],
      role: "comms",
    };
  }
  if (/aha\s*led\s*kickoff\s*reminder/i.test(name)) {
    return {
      dateCol: "Date: AHA Led Kickoff Reminder",
      fallbackDateCol: "Kickoff Date",
      sentCols: ["Kickoff Sent", "Email #3: Kickoff Reminder"],
      role: "volunteer",
    };
  }
  if (/school\s*led\s*kickoff\s*reminder/i.test(name)) {
    return {
      dateCol: "Date: School Led Kickoff Reminder",
      fallbackDateCol: "Kickoff Date",
      sentCols: ["Kickoff Sent", "Email #3: Kickoff Reminder"],
      role: "volunteer",
    };
  }
  if (/kickoff\s*reminder/i.test(name)) {
    return {
      dateCol: "Kickoff Date",
      fallbackDateCol: null,
      sentCols: ["Kickoff Sent", "Email #3: Kickoff Reminder"],
      role: "volunteer",
    };
  }
  if (/save\s*the\s*date|email\s*1\b/i.test(name)) {
    return {
      dateCol: "Save the Date",
      fallbackDateCol: null,
      sentCols: ["Save the Date Sent", "Email #4: Save the Date"],
      role: "comms",
    };
  }
  if (/final\s*social\s*media|thanks.*social\s*media/i.test(name)) {
    return {
      dateCol: "Final Social Media",
      fallbackDateCol: null,
      sentCols: ["Final Social Media Sent", "Email #8: Thanks & Social"],
      role: "comms",
    };
  }
  if (/last\s*chance|email\s*4\b/i.test(name)) {
    return {
      dateCol: "Last Chance",
      fallbackDateCol: null,
      sentCols: ["Last Chance Sent", "Email #7: Last Chance"],
      role: "comms",
    };
  }
  if (/mid\s*event|email\s*3\b/i.test(name)) {
    return {
      dateCol: "Mid Event",
      fallbackDateCol: null,
      sentCols: ["Mid Event Sent", "Email #6: Mid Event"],
      role: "comms",
    };
  }
  if (/kickoff|email\s*2\b/i.test(name)) {
    return {
      dateCol: "Kickoff Date",
      fallbackDateCol: null,
      sentCols: ["Kickoff Sent", "Email #5: Kickoff"],
      role: "comms",
    };
  }
  return {
    dateCol: null,
    fallbackDateCol: null,
    sentCols: [],
    role: "comms",
  };
}

function inferEmailMetaForTemplate(tmpl, row = null) {
  const fileName = tmpl ? tmpl.name : "";
  const rule = inferEmailRuleForTemplate(fileName);
  const dateCol = rule.dateCol || (tmpl && tmpl.dateCol) || null;
  const fallbackDateCol = rule.fallbackDateCol || null;
  let recipientRole = rule.role || "comms";

  if (Array.isArray(tmpl && tmpl.placeholders) && tmpl.placeholders.length > 0) {
    const norms = tmpl.placeholders.map((tok) => normalizeMergeKey(tok));
    if (norms.includes("volunteername") && !norms.includes("commsname")) {
      recipientRole = "volunteer";
    }
  }

  let dateColUsed = null;
  let isoDate = "";
  if (row) {
    const primary = dateCol ? lookupRowValueByHeaders(row, [dateCol]) : { col: null, value: null };
    const primaryIso = toIsoDateInputValue(primary.value);
    if (primaryIso) {
      isoDate = primaryIso;
      dateColUsed = primary.col || dateCol;
    } else if (fallbackDateCol) {
      const fb = lookupRowValueByHeaders(row, [fallbackDateCol]);
      const fbIso = toIsoDateInputValue(fb.value);
      if (fbIso) {
        isoDate = fbIso;
        dateColUsed = fb.col || fallbackDateCol;
      }
    }
  }

  let isAlreadySent = false;
  let sentColMatched = null;
  let sentLabel = "";
  if (row && rule.sentCols.length > 0) {
    const NEGATIVE_SENT_VALUES = new Set(["", "0", "false", "no", "n", "unsent", "pending"]);
    for (const candidate of rule.sentCols) {
      const found = lookupRowValueByHeaders(row, [candidate]);
      const str = cleanStr(found.value);
      if (str && !NEGATIVE_SENT_VALUES.has(str.toLowerCase())) {
        isAlreadySent = true;
        sentColMatched = found.col || candidate;
        sentLabel = `${sentColMatched}: ${str}`;
        break;
      }
    }
  }

  return {
    dateCol,
    fallbackDateCol,
    dateColUsed,
    isoDate,
    recipientRole,
    sentCols: rule.sentCols,
    isAlreadySent,
    sentColMatched,
    sentLabel,
  };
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
