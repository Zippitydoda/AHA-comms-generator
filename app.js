/* KHC Communication Merge Studio — School Packages, Secretary Emails & Live Preview */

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

const CORE_DATE_COLUMNS = new Set([
  "Kickoff Date",
  "Donations Due Date",
  "Save the Date",
  "Staff Email Date",
  "Save the Date Teacher Date",
  "Mid Event",
  "Mid Event Teacher Date",
  "Last Chance",
  "Last Chance Teacher Date",
  "Final Social Media",
]);

const CORE_EDITOR_COLUMNS = new Set([
  "School Name",
  "Comms Name",
  "Volunteer Name",
  "Incentives",
  "Save the Date",
  "Kickoff Date",
  "Mid Event",
  "Last Chance",
  "Donations Due Date",
  "Save the Date Teacher Date",
  "Mid Event Teacher Date",
  "Last Chance Teacher Date",
  "Friendly URL",
  "Google Drive Folder Link",
]);

const MERGE_KEY_ALIASES = {
  savethedatedate: "Save the Date Teacher Date",
  mideventdate: "Mid Event Teacher Date",
  lastchancedate: "Last Chance Teacher Date",
  donationsdue: "Donations Due Date",
  teacherstd: "Save the Date Teacher Date",
  teachermidevent: "Mid Event Teacher Date",
  teacherlastchance: "Last Chance Teacher Date",
  volunteeremailaddress: "Volunteer Email",
  commsemailaddress: "Comms Email",
  googledrivecommsfolderlink: "Google Drive Folder Link",
  datesavethedate: "Save the Date",
  datestaff: "Staff Email Date",
  datemidevent: "Mid Event",
  datelastchance: "Last Chance",
  datethankssocialmedia: "Final Social Media",
  giftcards: "Target Gift Cards",
};

const COMMS_HEADER_TO_CANONICAL = {
  schoolname: "School Name",
  volunteername: "Volunteer Name",
  volunteeremailaddress: "Volunteer Email",
  commsname: "Comms Name",
  commsemailaddress: "Comms Email",
  friendlyurl: "Friendly URL",
  googledrivecommsfolderlink: "Google Drive Folder Link",
  kickoffdate: "Kickoff Date",
  donationsdue: "Donations Due Date",
  incentives: "Incentives",
  datesavethedate: "Save the Date",
  datestaff: "Staff Email Date",
  teacherstd: "Save the Date Teacher Date",
  datemidevent: "Mid Event",
  teachermidevent: "Mid Event Teacher Date",
  datelastchance: "Last Chance",
  teacherlastchance: "Last Chance Teacher Date",
  datethankssocialmedia: "Final Social Media",
};

const CORE_TEXT_OR_LINK_COLUMNS = new Set([
  "School Name",
  "Volunteer Name",
  "Volunteer Email",
  "Comms Name",
  "Comms Email",
  "Friendly URL",
  "Google Drive Folder Link",
  "Incentives",
  "Target Gift Cards",
  "Grab Bags",
]);

const MONTHS_SHORT = [
  "Jan", "Feb", "Mar", "Apr", "May", "Jun",
  "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
];

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_NS = "http://www.w3.org/XML/1998/namespace";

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

// ---------------- Formatting Helpers ----------------

function isMissing(val) {
  if (val === null || val === undefined) return true;
  if (typeof val === "number" && Number.isNaN(val)) return true;
  return false;
}

function cleanStr(val) {
  if (isMissing(val)) return "";
  return String(val).replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
}

function normalizeHttpUrl(val) {
  if (val === 0) return "";
  const s = cleanStr(val);
  if (!s || s === "0") return "";
  if (/^https?:\/\//i.test(s)) return s;
  // Reject non-HTTP(S) URI schemes (javascript:, data:, vbscript:, file:, etc.)
  if (/^[a-z][a-z0-9+.-]*:/i.test(s)) return "";
  return `https://${s.replace(/^\/+/, "")}`;
}

function isSafePreviewHref(href) {
  return /^(https?:\/\/|mailto:|#)/i.test(String(href || "").trim());
}

function formatIncentives(val) {
  if (val === 0) return "";
  const text = cleanStr(val);
  if (!text || text === "0") return "";
  const lines = [];
  for (const line of text.split("\n")) {
    const cleaned = line.trim().replace(/^[•\-*]+\s*/, "").trim();
    if (cleaned) {
      lines.push(`• ${cleaned}`);
    }
  }
  return lines.join("\n");
}

function parseExcelDateParts(val) {
  if (isMissing(val)) return null;

  if (typeof val === "number") {
    // Reject Excel epoch/blank-formula serials (0 = 1899-12-30, 1 = 1899-12-31, 2 = 1900-01-01)
    if (val <= 2) return null;
    const parsed = XLSX.SSF.parse_date_code(val);
    if (parsed && parsed.y > 1900 && parsed.m && parsed.d) {
      return { y: parsed.y, m: parsed.m, d: parsed.d };
    }
    return null;
  }

  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    if (val.getFullYear() <= 1900) return null;
    return {
      y: val.getFullYear(),
      m: val.getMonth() + 1,
      d: val.getDate(),
    };
  }

  const s = String(val).trim();
  if (!s) return null;

  // ISO YYYY-MM-DD (avoid UTC shift)
  const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (iso) {
    const y = Number(iso[1]);
    if (y <= 1900) return null;
    return { y, m: Number(iso[2]), d: Number(iso[3]) };
  }

  // US M/D/YYYY or M-D-YYYY
  const us = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
  if (us) {
    const yr = us[3].length === 2 ? 2000 + Number(us[3]) : Number(us[3]);
    if (yr <= 1900) return null;
    return { y: yr, m: Number(us[1]), d: Number(us[2]) };
  }

  // Pure numeric Excel serial stored as string
  if (/^\d+(\.\d+)?$/.test(s)) {
    const num = Number(s);
    if (num <= 2) return null;
    const parsed = XLSX.SSF.parse_date_code(num);
    if (parsed && parsed.y > 1900 && parsed.m && parsed.d) {
      return { y: parsed.y, m: parsed.m, d: parsed.d };
    }
  }

  const fallback = new Date(s);
  if (!Number.isNaN(fallback.getTime())) {
    if (fallback.getFullYear() <= 1900) return null;
    return {
      y: fallback.getFullYear(),
      m: fallback.getMonth() + 1,
      d: fallback.getDate(),
    };
  }
  return null;
}

function toIsoDateInputValue(val) {
  const parts = parseExcelDateParts(val);
  if (!parts || parts.m < 1 || parts.m > 12 || parts.d < 1 || parts.d > 31) return "";
  const y = String(parts.y).padStart(4, "0");
  const m = String(parts.m).padStart(2, "0");
  const d = String(parts.d).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function formatDateText(val) {
  const parts = parseExcelDateParts(val);
  if (!parts || parts.m < 1 || parts.m > 12) return "";
  return `${MONTHS_SHORT[parts.m - 1]} ${String(parts.d).padStart(2, "0")}`;
}

function formatDateFilename(val) {
  const parts = parseExcelDateParts(val);
  if (!parts || parts.m < 1 || parts.m > 12) return "";
  return `${MONTHS_SHORT[parts.m - 1]}${String(parts.d).padStart(2, "0")}`;
}

function sanitizeFilename(name) {
  return String(name || "")
    .replace(/[\x00-\x1f<>:"/\\|?*]/g, "")
    .replace(/[. ]+$/, "")
    .trim();
}

function normalizeMergeKey(name) {
  return String(name || "")
    .replace(/^\{\{|\}\}$/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "");
}

function isDateColumn(colName, val) {
  if (!colName) return false;
  if (CORE_DATE_COLUMNS.has(colName)) return true;
  if (state.excelDateColumns && state.excelDateColumns.has(colName)) return true;
  if (/\bdate\b/i.test(colName)) return true;
  if (val instanceof Date && !Number.isNaN(val.getTime())) return true;
  return false;
}

function formatMergeColumnValue(colName, val) {
  const norm = normalizeMergeKey(colName);
  if (norm === "incentives") return formatIncentives(val);
  if (norm === "friendlyurl" || norm === "googledrivefolderlink") {
    return normalizeHttpUrl(val);
  }
  if (isDateColumn(colName, val)) return formatDateText(val);
  return cleanStr(val);
}

function buildNormalizedLookupFromMap(textMap) {
  const map = Object.create(null);
  if (!textMap) return map;
  for (const [key, value] of Object.entries(textMap)) {
    if (!key) continue;
    const norm = normalizeMergeKey(key);
    if (!norm) continue;
    if (!(norm in map)) {
      map[norm] = {
        value: value == null ? "" : String(value),
        isIncentives: norm === "incentives",
      };
    }
  }
  return map;
}

function buildReplacements(row) {
  const schoolName = cleanStr(row["School Name"]);
  const friendlyUrl = normalizeHttpUrl(row["Friendly URL"]);
  const driveLink = normalizeHttpUrl(row["Google Drive Folder Link"]);

  const textMap = {
    "{{SchoolName}}": schoolName,
    "{{VolunteerName}}": cleanStr(row["Volunteer Name"]),
    "{{VolunteerEmail}}": cleanStr(row["Volunteer Email"]),
    "{{CommsName}}": cleanStr(row["Comms Name"]),
    "{{COMMSNAME}}": cleanStr(row["Comms Name"]),
    "{{CommsEmail}}": cleanStr(row["Comms Email"]),
    "{{FriendlyURL}}": friendlyUrl,
    "{{KickoffDate}}": formatDateText(row["Kickoff Date"]),
    "{{DonationsDueDate}}": formatDateText(row["Donations Due Date"]),
    "{{Incentives}}": formatIncentives(row["Incentives"]),
    "{{GoogleDriveFolderLink}}": driveLink,
    "{{SaveTheDate}}": formatDateText(row["Save the Date"]),
    "{{StaffEmailDate}}": formatDateText(row["Staff Email Date"]),
    "{{SaveTheDateDate}}": formatDateText(row["Save the Date Teacher Date"]),
    "{{SaveTheDateTeacherDate}}": formatDateText(row["Save the Date Teacher Date"]),
    "{{MidEvent}}": formatDateText(row["Mid Event"]),
    "{{MidEventDate}}": formatDateText(row["Mid Event Teacher Date"]),
    "{{MidEventTeacherDate}}": formatDateText(row["Mid Event Teacher Date"]),
    "{{LastChance}}": formatDateText(row["Last Chance"]),
    "{{LastChanceDate}}": formatDateText(row["Last Chance Teacher Date"]),
    "{{LastChanceTeacherDate}}": formatDateText(row["Last Chance Teacher Date"]),
    "{{FinalSocialMedia}}": formatDateText(row["Final Social Media"]),
  };

  const normalizedMap = Object.create(null);

  // Dynamically populate from every non-internal column present on the row
  for (const [colName, rawVal] of Object.entries(row || {})) {
    if (!colName || colName.startsWith("_")) continue;
    const norm = normalizeMergeKey(colName);
    if (!norm) continue;
    const formatted = formatMergeColumnValue(colName, rawVal);
    normalizedMap[norm] = {
      col: colName,
      value: formatted,
      isIncentives: norm === "incentives",
    };

    // Expose extra columns in textMap under a canonical {{NoSpaces}} key too
    const canonicalTag = `{{${colName.replace(/\s+/g, "")}}}`;
    const alreadyInTextMap = Object.keys(textMap).some(
      (k) => normalizeMergeKey(k) === norm
    );
    if (!alreadyInTextMap) {
      textMap[canonicalTag] = formatted;
    }
  }

  // Register legacy aliases only when not shadowing an exact Excel column
  for (const [aliasNorm, targetCol] of Object.entries(MERGE_KEY_ALIASES)) {
    if (targetCol in (row || {}) && !(aliasNorm in normalizedMap)) {
      normalizedMap[aliasNorm] = {
        col: targetCol,
        value: formatMergeColumnValue(targetCol, row[targetCol]),
        isIncentives: false,
      };
    }
  }

  // Ensure any hardcoded textMap entries (for rows missing some columns) still exist
  for (const [key, value] of Object.entries(textMap)) {
    const norm = normalizeMergeKey(key);
    if (norm && !(norm in normalizedMap)) {
      normalizedMap[norm] = {
        col: null,
        value: value == null ? "" : String(value),
        isIncentives: norm === "incentives",
      };
    }
  }

  return {
    schoolName,
    safeSchoolName: sanitizeFilename(schoolName) || "School",
    friendlyUrl,
    driveLink,
    textMap,
    normalizedMap,
  };
}

// ---------------- Template Classification & Output Naming ----------------

function findExpectedDef(list, fileName) {
  const lower = fileName.toLowerCase();
  return (
    list.find((item) => item.name.toLowerCase() === lower) ||
    list.find((item) => item.fyPattern && item.fyPattern.test(fileName)) ||
    null
  );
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

// ---------------- OpenXML (.docx) Merge Engine ----------------

function getRunText(runEl) {
  let out = "";
  for (let child = runEl.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    const local = child.localName;
    if (local === "t") {
      out += child.textContent || "";
    } else if (local === "br" || local === "cr") {
      const typeAttr = child.getAttributeNS(W_NS, "type") || child.getAttribute("w:type");
      if (!typeAttr || typeAttr === "textWrapping") {
        out += "\n";
      }
    } else if (local === "tab") {
      out += "\t";
    }
  }
  return out;
}

function setRunText(xmlDoc, runEl, newText) {
  // Preserve <w:rPr> and non-text children (<w:drawing>, <w:fldChar>, page breaks, etc.);
  // only remove text, tab, and textWrapping break children.
  const toRemove = [];
  for (let child = runEl.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    const local = child.localName;
    if (local === "t" || local === "cr" || local === "tab") {
      toRemove.push(child);
    } else if (local === "br") {
      const typeAttr = child.getAttributeNS(W_NS, "type") || child.getAttribute("w:type");
      if (!typeAttr || typeAttr === "textWrapping") {
        toRemove.push(child);
      }
    }
  }
  for (const node of toRemove) {
    runEl.removeChild(node);
  }

  if (!newText) return;

  const lines = newText.split("\n");
  for (let lineIdx = 0; lineIdx < lines.length; lineIdx++) {
    if (lineIdx > 0) {
      runEl.appendChild(xmlDoc.createElementNS(W_NS, "w:br"));
    }
    const tabParts = lines[lineIdx].split("\t");
    for (let tabIdx = 0; tabIdx < tabParts.length; tabIdx++) {
      if (tabIdx > 0) {
        runEl.appendChild(xmlDoc.createElementNS(W_NS, "w:tab"));
      }
      const seg = tabParts[tabIdx];
      if (seg.length > 0) {
        const tEl = xmlDoc.createElementNS(W_NS, "w:t");
        if (/^\s|\s$/.test(seg) || seg.includes("  ")) {
          tEl.setAttributeNS(XML_NS, "xml:space", "preserve");
        }
        tEl.textContent = seg;
        runEl.appendChild(tEl);
      }
    }
  }
}

function getDirectChildRuns(parentEl) {
  const runs = [];
  for (let child = parentEl.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === 1 && child.namespaceURI === W_NS && child.localName === "r") {
      runs.push(child);
    }
  }
  return runs;
}

function replaceInRuns(xmlDoc, runs, replacements, normalizedMap = null) {
  if (!runs || runs.length === 0) return;

  const lookup = normalizedMap || buildNormalizedLookupFromMap(replacements);
  if (!lookup || Object.keys(lookup).length === 0) return;

  let searchFrom = 0;

  while (true) {
    const runTexts = runs.map(getRunText);
    const fullText = runTexts.join("");
    const tokenRegex = /\{\{[^{}]+\}\}/g;
    tokenRegex.lastIndex = searchFrom;
    const match = tokenRegex.exec(fullText);
    if (!match) break;

    const rawToken = match[0];
    const matchStart = match.index;
    const matchEnd = matchStart + rawToken.length;
    const norm = normalizeMergeKey(rawToken);
    const entry = norm ? lookup[norm] : null;

    if (!entry) {
      // Leave unmatched {{...}} tags untouched so typos stand out
      searchFrom = matchEnd;
      continue;
    }

    let pos = 0;
    let firstIdx = null;
    let lastIdx = null;
    let firstOffset = 0;
    let lastOffset = 0;

    for (let i = 0; i < runs.length; i++) {
      const runStart = pos;
      const runEnd = pos + runTexts[i].length;
      if (firstIdx === null && runEnd > matchStart) {
        firstIdx = i;
        firstOffset = matchStart - runStart;
      }
      if (runStart < matchEnd) {
        lastIdx = i;
        lastOffset = matchEnd - runStart;
      }
      pos = runEnd;
      if (pos >= matchEnd) break;
    }

    if (firstIdx === null || lastIdx === null) break;

    let replacementValue = entry.value;
    if (
      entry.isIncentives &&
      replacementValue &&
      fullText.slice(0, matchStart).trim() &&
      !fullText.slice(0, matchStart).endsWith("\n")
    ) {
      replacementValue = "\n" + replacementValue;
    }

    if (firstIdx === lastIdx) {
      const t = runTexts[firstIdx];
      setRunText(
        xmlDoc,
        runs[firstIdx],
        t.slice(0, firstOffset) + replacementValue + t.slice(lastOffset)
      );
    } else {
      setRunText(
        xmlDoc,
        runs[firstIdx],
        runTexts[firstIdx].slice(0, firstOffset) + replacementValue
      );
      for (let i = firstIdx + 1; i < lastIdx; i++) {
        setRunText(xmlDoc, runs[i], "");
      }
      setRunText(xmlDoc, runs[lastIdx], runTexts[lastIdx].slice(lastOffset));
    }

    searchFrom = matchStart + replacementValue.length;
  }
}

function replaceTextInXmlString(xmlString, textMap, normalizedMap = null) {
  const prologMatch = xmlString.match(/^<\?xml[^?]*\?>\s*/);
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlString, "application/xml");
  const lookup = normalizedMap || buildNormalizedLookupFromMap(textMap);

  const paragraphs = xmlDoc.getElementsByTagNameNS(W_NS, "p");
  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];
    replaceInRuns(xmlDoc, getDirectChildRuns(p), textMap, lookup);

    // Inspect runs inside <w:hyperlink>, <w:sdtContent>, <w:smartTag>, <w:ins>
    for (let child = p.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1 || child.namespaceURI !== W_NS) continue;
      if (
        child.localName === "hyperlink" ||
        child.localName === "smartTag" ||
        child.localName === "ins"
      ) {
        replaceInRuns(xmlDoc, getDirectChildRuns(child), textMap, lookup);
      } else if (child.localName === "sdt") {
        const sdtContents = child.getElementsByTagNameNS(W_NS, "sdtContent");
        for (let s = 0; s < sdtContents.length; s++) {
          replaceInRuns(xmlDoc, getDirectChildRuns(sdtContents[s]), textMap, lookup);
        }
      }
    }
  }

  let serialized = new XMLSerializer().serializeToString(xmlDoc);
  if (prologMatch && !serialized.startsWith("<?xml")) {
    serialized = prologMatch[0] + serialized;
  }
  return serialized;
}

function extractPlaceholdersFromXmlString(xmlString, foundSet, foundList) {
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlString, "application/xml");
  const paragraphs = xmlDoc.getElementsByTagNameNS(W_NS, "p");

  function scanRuns(runs) {
    if (!runs || runs.length === 0) return;
    const text = runs.map(getRunText).join("");
    const matches = text.match(/\{\{[^{}]+\}\}/g);
    if (!matches) return;
    for (const token of matches) {
      const key = token.trim();
      if (!foundSet.has(key)) {
        foundSet.add(key);
        foundList.push(key);
      }
    }
  }

  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];
    scanRuns(getDirectChildRuns(p));

    for (let child = p.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1 || child.namespaceURI !== W_NS) continue;
      if (
        child.localName === "hyperlink" ||
        child.localName === "smartTag" ||
        child.localName === "ins"
      ) {
        scanRuns(getDirectChildRuns(child));
      } else if (child.localName === "sdt") {
        const sdtContents = child.getElementsByTagNameNS(W_NS, "sdtContent");
        for (let s = 0; s < sdtContents.length; s++) {
          scanRuns(getDirectChildRuns(sdtContents[s]));
        }
      }
    }
  }
}

async function extractPlaceholdersFromDocx(templateBuffer) {
  const zip = await JSZip.loadAsync(templateBuffer);
  const xmlTargets = Object.keys(zip.files).filter((p) =>
    /^word\/(document|header\d*|footer\d*)\.xml$/i.test(p)
  );
  const foundSet = new Set();
  const foundList = [];
  for (const xmlPath of xmlTargets) {
    const xmlStr = await zip.file(xmlPath).async("string");
    extractPlaceholdersFromXmlString(xmlStr, foundSet, foundList);
  }
  return foundList;
}

function analyzeTemplateMergeFields(placeholders, row = null, excelColumns = state.excelColumns) {
  const matched = [];
  const unmatched = [];
  const colByNorm = Object.create(null);

  const colsSource =
    excelColumns && excelColumns.length > 0
      ? excelColumns
      : row
        ? Object.keys(row).filter((k) => !k.startsWith("_"))
        : [];

  for (const col of colsSource) {
    const norm = normalizeMergeKey(col);
    if (norm && !(norm in colByNorm)) {
      colByNorm[norm] = col;
    }
  }

  for (const [aliasNorm, targetCol] of Object.entries(MERGE_KEY_ALIASES)) {
    const targetNorm = normalizeMergeKey(targetCol);
    if (targetNorm in colByNorm && !(aliasNorm in colByNorm)) {
      colByNorm[aliasNorm] = colByNorm[targetNorm];
    }
  }

  for (const token of placeholders || []) {
    const norm = normalizeMergeKey(token);
    const col = norm ? colByNorm[norm] : null;
    if (col) {
      matched.push({
        token,
        col,
        isExtra: !CORE_EDITOR_COLUMNS.has(col),
        isDate: isDateColumn(col, row ? row[col] : null),
      });
    } else {
      unmatched.push({ token });
    }
  }

  return { matched, unmatched };
}

function updateHyperlinksInRelsXml(relsXmlString, friendlyUrl, driveLink) {
  const prologMatch = relsXmlString.match(/^<\?xml[^?]*\?>\s*/);
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(relsXmlString, "application/xml");

  const rels = xmlDoc.getElementsByTagName("Relationship");
  let changed = false;

  for (let i = 0; i < rels.length; i++) {
    const rel = rels[i];
    const type = rel.getAttribute("Type") || "";
    if (!type.toLowerCase().includes("hyperlink")) continue;

    const targetRaw = rel.getAttribute("Target") || "";
    const normalized = targetRaw.trim().replace(/\/+$/, "").toLowerCase();

    if (normalized === "https://replace-me" && friendlyUrl) {
      rel.setAttribute("Target", friendlyUrl);
      changed = true;
    } else if (normalized === "https://replace-google-folder" && driveLink) {
      rel.setAttribute("Target", driveLink);
      changed = true;
    }
  }

  if (!changed) return relsXmlString;

  let serialized = new XMLSerializer().serializeToString(xmlDoc);
  if (prologMatch && !serialized.startsWith("<?xml")) {
    serialized = prologMatch[0] + serialized;
  }
  return serialized;
}

async function generateMergedDocx(templateBuffer, mergeInfo, options = {}) {
  const { previewFast = false } = options;
  const zip = await JSZip.loadAsync(templateBuffer);

  // Replace text in document.xml + any headers/footers
  const xmlTargets = Object.keys(zip.files).filter((p) =>
    /^word\/(document|header\d*|footer\d*)\.xml$/i.test(p)
  );
  for (const xmlPath of xmlTargets) {
    const originalXml = await zip.file(xmlPath).async("string");
    const updatedXml = replaceTextInXmlString(
      originalXml,
      mergeInfo.textMap,
      mergeInfo.normalizedMap
    );
    zip.file(xmlPath, updatedXml);
  }

  // Replace hyperlinks in word/_rels/*.rels
  const relsTargets = Object.keys(zip.files).filter((p) =>
    /^word\/_rels\/.*\.rels$/i.test(p)
  );
  for (const relPath of relsTargets) {
    const originalRels = await zip.file(relPath).async("string");
    const updatedRels = updateHyperlinksInRelsXml(
      originalRels,
      mergeInfo.friendlyUrl,
      mergeInfo.driveLink
    );
    zip.file(relPath, updatedRels);
  }

  if (previewFast) {
    return zip.generateAsync({
      type: "uint8array",
      compression: "STORE",
    });
  }

  return zip.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
}

// ---------------- Excel & File Ingestion ----------------

function normalizeHeaderText(raw) {
  return String(raw || "").replace(/\s+/g, " ").trim();
}

function resolveCanonicalHeader(rawHeader) {
  const cleaned = normalizeHeaderText(rawHeader);
  if (!cleaned) return "";
  const norm = normalizeMergeKey(cleaned);
  return COMMS_HEADER_TO_CANONICAL[norm] || cleaned;
}

function getPopulatedSheetBounds(sheet) {
  if (!sheet || !XLSX.utils || !XLSX.utils.decode_cell) return null;
  let minR = Infinity;
  let maxR = -1;
  let minC = Infinity;
  let maxC = -1;
  for (const key of Object.keys(sheet)) {
    if (key.startsWith("!")) continue;
    const cell = sheet[key];
    if (!cell || cell.v === undefined || cell.v === null || cell.v === "") continue;
    const coord = XLSX.utils.decode_cell(key);
    if (!coord || Number.isNaN(coord.r) || Number.isNaN(coord.c)) continue;
    if (coord.r < minR) minR = coord.r;
    if (coord.r > maxR) maxR = coord.r;
    if (coord.c < minC) minC = coord.c;
    if (coord.c > maxC) maxC = coord.c;
  }
  if (maxR < 0 || maxC < 0) return null;
  return { s: { r: minR, c: minC }, e: { r: maxR, c: maxC } };
}

function findHeaderRowIndex(sheet, bounds = null) {
  const range = bounds || getPopulatedSheetBounds(sheet);
  if (!range) return 0;
  const maxRow = Math.min(range.e.r, range.s.r + 5);
  for (let r = range.s.r; r <= maxRow; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = sheet[addr];
      if (!cell || cell.v === undefined || cell.v === null) continue;
      const norm = normalizeMergeKey(normalizeHeaderText(cell.v));
      if (norm === "schoolname") {
        return r;
      }
    }
  }
  return range.s.r;
}

function isSheetHidden(workbook, sheetIndex) {
  const meta = workbook && workbook.Workbook && workbook.Workbook.Sheets && workbook.Workbook.Sheets[sheetIndex];
  return Boolean(meta && meta.Hidden);
}

function selectWorksheetForMerge(workbook) {
  const names = workbook.SheetNames || [];
  // 1. Prefer "Comms" tab (primary tracker tab)
  const commsExact = names.find((n) => n.trim().toLowerCase() === "comms");
  if (commsExact) return commsExact;

  // 2. Next prefer "Comms Mail Merge" (legacy standalone workbook)
  const mergeExact = names.find((n) => n.trim().toLowerCase() === "comms mail merge");
  if (mergeExact) return mergeExact;

  // 3. Otherwise pick the first visible sheet containing a "School Name" header
  for (let i = 0; i < names.length; i++) {
    if (isSheetHidden(workbook, i)) continue;
    const sheet = workbook.Sheets[names[i]];
    const range = getPopulatedSheetBounds(sheet);
    if (!range) continue;
    const maxRow = Math.min(range.e.r, range.s.r + 5);
    for (let r = range.s.r; r <= maxRow; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const cell = sheet[XLSX.utils.encode_cell({ r, c })];
        if (cell && cell.v !== undefined && cell.v !== null) {
          if (normalizeMergeKey(normalizeHeaderText(cell.v)) === "schoolname") {
            return names[i];
          }
        }
      }
    }
  }

  // 4. Fallback to first visible sheet, or first sheet
  const firstVisible = names.find((_, idx) => !isSheetHidden(workbook, idx));
  return firstVisible || names[0];
}

function detectExcelDateColumns(sheet, headers, headerRowIdx = 0, bounds = null) {
  const dateCols = new Set();
  for (const h of headers) {
    if (CORE_DATE_COLUMNS.has(h) || /\bdate\b/i.test(h)) {
      dateCols.add(h);
    }
  }
  const range = bounds || getPopulatedSheetBounds(sheet);
  if (!range) return dateCols;

  const colIndexToHeader = new Map();
  for (let c = range.s.c; c <= range.e.c; c++) {
    const addr = XLSX.utils.encode_cell({ r: headerRowIdx, c });
    const cell = sheet[addr];
    if (cell && cell.v !== undefined && cell.v !== null) {
      const canonical = resolveCanonicalHeader(cell.v);
      if (canonical) colIndexToHeader.set(c, canonical);
    }
  }

  for (let r = headerRowIdx + 1; r <= range.e.r; r++) {
    for (const [c, header] of colIndexToHeader.entries()) {
      if (dateCols.has(header)) continue;
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = sheet[addr];
      if (!cell || cell.v === undefined || cell.v === null || cell.v === "") continue;
      if (cell.t === "d") {
        dateCols.add(header);
      } else if (
        cell.t === "n" &&
        cell.z &&
        XLSX.SSF &&
        typeof XLSX.SSF.is_date === "function" &&
        XLSX.SSF.is_date(cell.z)
      ) {
        dateCols.add(header);
      }
    }
  }

  return dateCols;
}

function readRowsFromSheet(sheet, headerRowIdx, dateCols, bounds = null) {
  const range = bounds || getPopulatedSheetBounds(sheet);
  if (!range) return { headers: [], rows: [] };

  // Map column index -> canonical header (keep first occurrence if duplicate, prefer explicit Kickoff Date over Date: Kickoff Day)
  const colDefs = [];
  const seenCanonical = new Set();
  for (let c = range.s.c; c <= range.e.c; c++) {
    const cell = sheet[XLSX.utils.encode_cell({ r: headerRowIdx, c })];
    if (!cell || cell.v === undefined || cell.v === null) continue;
    const rawHeader = normalizeHeaderText(cell.v);
    if (!rawHeader) continue;
    const canonical = resolveCanonicalHeader(rawHeader);
    colDefs.push({ c, rawHeader, canonical });
    seenCanonical.add(canonical);
  }

  // Determine which columns are non-numeric (text/contact/URL/incentives) so formula-blank 0s are cleaned
  const nonNumericCols = new Set(CORE_TEXT_OR_LINK_COLUMNS);
  for (let r = headerRowIdx + 1; r <= range.e.r; r++) {
    for (const { c, canonical } of colDefs) {
      if (nonNumericCols.has(canonical)) continue;
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      if (cell && cell.t === "s" && String(cell.v || "").trim() !== "") {
        nonNumericCols.add(canonical);
      }
    }
  }

  const orderedHeaders = Array.from(seenCanonical);
  const rows = [];

  for (let r = headerRowIdx + 1; r <= range.e.r; r++) {
    const rowObj = {};
    for (const h of orderedHeaders) {
      rowObj[h] = null;
    }

    let hasAnyValue = false;
    for (const { c, canonical } of colDefs) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      if (!cell || cell.v === undefined || cell.v === null || cell.v === "") {
        continue;
      }

      let val = cell.v;
      const isDateCol = dateCols.has(canonical);

      // Clean Excel blank-formula artifacts: 0 or 12/30/1899 / 12/31/1899
      if (isDateCol && typeof val === "number" && val <= 2) {
        val = null;
      } else if (cell.f && val === 0 && (nonNumericCols.has(canonical) || isDateCol)) {
        val = null;
      } else if (CORE_TEXT_OR_LINK_COLUMNS.has(canonical) && (val === 0 || String(val).trim() === "0")) {
        val = null;
      }

      if (val !== null) {
        hasAnyValue = true;
        // Don't overwrite a populated canonical value with an empty/duplicate column
        if (rowObj[canonical] === null || rowObj[canonical] === "") {
          rowObj[canonical] = val;
        }
      }
    }

    if (hasAnyValue) {
      rows.push(rowObj);
    }
  }

  return { headers: orderedHeaders, rows };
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

function showUploadError(message) {
  const statusEl = document.getElementById("excelStatus");
  if (!statusEl) return;
  statusEl.classList.remove("hidden", "status-ok", "status-warn");
  statusEl.classList.add("status-err");
  statusEl.textContent = message;
}

function parseExcelBuffer(buffer, fileName) {
  const workbook = XLSX.read(buffer, { type: "array", raw: true, cellDates: false, cellNF: true });
  const selectedSheetName = selectWorksheetForMerge(workbook);
  const sheet = workbook.Sheets[selectedSheetName];
  const bounds = getPopulatedSheetBounds(sheet);
  const headerRowIdx = findHeaderRowIndex(sheet, bounds);

  // First pass to collect canonical headers and detect date columns
  const initialHeaders = [];
  if (sheet && bounds) {
    for (let c = bounds.s.c; c <= bounds.e.c; c++) {
      const cell = sheet[XLSX.utils.encode_cell({ r: headerRowIdx, c })];
      if (cell && cell.v !== undefined && cell.v !== null) {
        const canonical = resolveCanonicalHeader(cell.v);
        if (canonical && !initialHeaders.includes(canonical)) {
          initialHeaders.push(canonical);
        }
      }
    }
  }

  const detectedDateCols = detectExcelDateColumns(sheet, initialHeaders, headerRowIdx, bounds);
  const { headers: orderedHeaders, rows: normalizedRows } = readRowsFromSheet(
    sheet,
    headerRowIdx,
    detectedDateCols,
    bounds
  );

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

// ---------------- Template Ordering & Filtering ----------------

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
    const usedIds = new Set();
    const ordered = [];

    for (const exp of expectedDefs) {
      const match = loadedItems.find(
        (it) =>
          !usedIds.has(it.id) &&
          (it.name.toLowerCase() === exp.name.toLowerCase() ||
            (exp.fyPattern && exp.fyPattern.test(it.name)))
      );
      if (match) {
        ordered.push(match);
        usedIds.add(match.id);
      }
    }

    for (const it of loadedItems) {
      if (!usedIds.has(it.id)) {
        ordered.push(it);
      }
    }
    return ordered;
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

// ---------------- UI Rendering ----------------

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function formatChecklistShortLabel(fileName) {
  return fileName
    .replace(/^(\d+)\s+TEMPLATE\s*-\s*/i, "$1. ")
    .replace(/^TEMPLATE\s*-\s*/i, "")
    .replace(/^SCHOOL\s*-\s*/i, "");
}

function renderSingleTemplateGroupChecklist({
  listEl,
  badgeEl,
  wrapEl,
  expectedDefs,
  category,
}) {
  const loadedInCat = Array.from(state.templates.values()).filter((t) => t.category === category);
  const usedIds = new Set();
  const htmlItems = [];
  let matchedCount = 0;

  for (const exp of expectedDefs) {
    const found = loadedInCat.find(
      (it) =>
        !usedIds.has(it.id) &&
        (it.name.toLowerCase() === exp.name.toLowerCase() ||
          (exp.fyPattern && exp.fyPattern.test(it.name)))
    );
    if (found) {
      usedIds.add(found.id);
      matchedCount++;
    }

    const displaySource = found ? found.name : exp.name;
    const shortLabel = formatChecklistShortLabel(displaySource);
    const activePreview = found && state.preview.templateId === found.id;

    htmlItems.push(`
      <li class="template-item ${found ? "loaded clickable" : ""} ${activePreview ? "active-preview" : ""}"
          ${found ? `data-template-id="${escapeHtml(found.id)}" role="button" tabindex="0"` : ""}
          title="${escapeHtml(found ? `Click to preview ${found.name}` : exp.name)}">
        <span class="check-dot">${found ? "✓" : "•"}</span>
        <span class="t-name">${escapeHtml(shortLabel)}</span>
      </li>
    `);
  }

  // Additional templates within this same category
  for (const extraInCat of loadedInCat) {
    if (usedIds.has(extraInCat.id)) continue;
    const activePreview = state.preview.templateId === extraInCat.id;
    htmlItems.push(`
      <li class="template-item loaded extra clickable ${activePreview ? "active-preview" : ""}"
          data-template-id="${escapeHtml(extraInCat.id)}"
          role="button"
          tabindex="0"
          title="Click to preview ${escapeHtml(extraInCat.name)}">
        <span class="check-dot">+</span>
        <span class="t-name">${escapeHtml(formatChecklistShortLabel(extraInCat.name))}</span>
      </li>
    `);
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

  // Extra custom templates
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
      .map((item) => {
        const activePreview = state.preview.templateId === item.id;
        return `
          <li class="template-item loaded extra clickable ${activePreview ? "active-preview" : ""}"
              data-template-id="${escapeHtml(item.id)}"
              role="button"
              tabindex="0"
              title="Click to preview ${escapeHtml(item.name)}">
            <span class="check-dot">+</span>
            <span class="t-name">${escapeHtml(item.name)}</span>
          </li>
        `;
      })
      .join("");
  } else {
    extraWrap.classList.add("hidden");
    extraList.innerHTML = "";
  }

  document.getElementById("clearTemplatesBtn").classList.toggle("hidden", state.templates.size === 0);
}

function buildSchoolRowHtml(row, idx) {
  const schoolName = cleanStr(row["School Name"]);
  const volunteer = cleanStr(row["Volunteer Name"]);
  const comms = cleanStr(row["Comms Name"]);
  const bullets = formatIncentives(row["Incentives"]);
  const bulletCount = bullets ? bullets.split("\n").length : 0;
  const friendlyUrl = normalizeHttpUrl(row["Friendly URL"]);
  const driveUrl = normalizeHttpUrl(row["Google Drive Folder Link"]);
  const modCount = row._modifiedCols ? row._modifiedCols.size : 0;
  const isPreviewing = state.preview.schoolIdx === idx;

  return `
    <tr data-school-row="${idx}" class="${isPreviewing ? "is-previewing-row" : ""}">
      <td class="col-check">
        <input type="checkbox" class="school-row-check" data-idx="${idx}" ${row._selected ? "checked" : ""} aria-label="Select ${escapeHtml(schoolName)}" />
      </td>
      <td>
        <div class="school-title-wrap">
          <span class="school-title">${escapeHtml(schoolName || "Unnamed School")}</span>
          ${modCount > 0 ? `<span class="edited-row-pill" title="${modCount} inline override(s) applied">Edited (${modCount})</span>` : ""}
        </div>
      </td>
      <td>
        <div class="mini-meta">
          <div><strong>Volunteer:</strong> ${escapeHtml(volunteer || "—")}</div>
          <div><strong>Comms:</strong> ${escapeHtml(comms || "—")}</div>
        </div>
      </td>
      <td>
        <div class="date-grid">
          <span>Email 1 / Staff:</span><span>${escapeHtml(formatDateText(row["Save the Date"]) || "—")}</span>
          <span>Email 2 (Kickoff):</span><span>${escapeHtml(formatDateText(row["Kickoff Date"]) || "—")}</span>
          <span>Email 3 (Mid):</span><span>${escapeHtml(formatDateText(row["Mid Event"]) || "—")}</span>
          <span>Email 4 (Last):</span><span>${escapeHtml(formatDateText(row["Last Chance"]) || "—")}</span>
        </div>
      </td>
      <td>
        <div class="date-grid">
          <span>Save Date:</span><span>${escapeHtml(formatDateText(row["Save the Date Teacher Date"]) || "—")}</span>
          <span>Mid Event:</span><span>${escapeHtml(formatDateText(row["Mid Event Teacher Date"]) || "—")}</span>
          <span>Last Chance:</span><span>${escapeHtml(formatDateText(row["Last Chance Teacher Date"]) || "—")}</span>
        </div>
      </td>
      <td>
        <span class="due-pill">${escapeHtml(formatDateText(row["Donations Due Date"]) || "—")}</span>
      </td>
      <td>
        ${
          bulletCount > 0
            ? `<details class="incentive-details">
                <summary>${bulletCount} bulleted line${bulletCount === 1 ? "" : "s"}</summary>
                <div class="incentive-preview">${escapeHtml(bullets)}</div>
              </details>`
            : `<span class="mini-meta">No incentives</span>`
        }
        <div class="link-badges">
          ${
            friendlyUrl
              ? `<a class="mini-tag" href="${escapeHtml(friendlyUrl)}" target="_blank" rel="noopener noreferrer">Friendly URL ↗</a>`
              : `<span class="mini-tag missing">No URL</span>`
          }
          ${
            driveUrl
              ? `<a class="mini-tag" href="${escapeHtml(driveUrl)}" target="_blank" rel="noopener noreferrer">Drive Folder ↗</a>`
              : `<span class="mini-tag missing">No Drive Link</span>`
          }
        </div>
      </td>
      <td>
        <button type="button" class="btn btn-ghost btn-sm open-school-preview-btn" data-idx="${idx}">
          Live Preview
        </button>
      </td>
    </tr>
  `;
}

function renderSchoolsTable() {
  const emptyEl = document.getElementById("emptyPreviewState");
  const wrapEl = document.getElementById("schoolsTableWrap");
  const tbody = document.getElementById("schoolsTableBody");

  if (state.schools.length === 0) {
    emptyEl.classList.remove("hidden");
    wrapEl.classList.add("hidden");
    return;
  }

  emptyEl.classList.add("hidden");
  wrapEl.classList.remove("hidden");
  tbody.innerHTML = state.schools.map((row, idx) => buildSchoolRowHtml(row, idx)).join("");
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
  const selected = state.schools.filter((s) => s._selected).length;
  document.getElementById("selectedSchoolsCount").textContent = String(selected);
  const allCheck = document.getElementById("selectAllSchools");
  allCheck.checked = state.schools.length > 0 && selected === state.schools.length;
  allCheck.indeterminate = selected > 0 && selected < state.schools.length;
  updateGenerateButtonState();
}

function updateGenerateButtonState() {
  const selectedCount = state.schools.filter((s) => s._selected).length;
  const enabledTemplatesCount = getOrderedTemplates({ includeDisabledGroups: false }).length;
  const btn = document.getElementById("generateBtn");
  const label = document.getElementById("generateBtnLabel");

  btn.disabled = selectedCount === 0 || enabledTemplatesCount === 0;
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

// ---------------- Live Preview Studio & Inline Field Editor ----------------

function revokeActivePreviewBlobs() {
  for (const url of state.preview.activeBlobUrls) {
    try {
      URL.revokeObjectURL(url);
    } catch (_) {
      // Ignore already revoked URLs
    }
  }
  state.preview.activeBlobUrls = [];
}

function collectBlobUrlsFromContainers(renderEl, styleEl) {
  const urls = new Set();
  renderEl.querySelectorAll("[src]").forEach((el) => {
    const src = el.getAttribute("src") || "";
    if (src.startsWith("blob:")) urls.add(src);
  });
  const cssText = styleEl ? styleEl.textContent || "" : "";
  const matches = cssText.matchAll(/blob:[^)"'\s]+/g);
  for (const m of matches) {
    urls.add(m[0]);
  }
  return Array.from(urls);
}

function setSyncStatus(mode, text) {
  const wrap = document.getElementById("previewSyncStatus");
  const label = document.getElementById("previewSyncLabel");
  wrap.classList.remove("is-rendering", "is-error");
  if (mode === "rendering") wrap.classList.add("is-rendering");
  if (mode === "error") wrap.classList.add("is-error");
  label.textContent = text;
}

function syncSchoolDropdownOptions() {
  const schoolSelect = document.getElementById("previewSchoolSelect");
  if (state.schools.length === 0) {
    schoolSelect.disabled = true;
    schoolSelect.innerHTML = `<option value="">Upload Comms Merge.xlsx first...</option>`;
    return;
  }

  if (state.preview.schoolIdx < 0 || state.preview.schoolIdx >= state.schools.length) {
    state.preview.schoolIdx = 0;
  }

  schoolSelect.disabled = false;
  schoolSelect.innerHTML = state.schools
    .map((row, idx) => {
      const name = cleanStr(row["School Name"]) || `School ${idx + 1}`;
      const modCount = row._modifiedCols ? row._modifiedCols.size : 0;
      const suffix = modCount > 0 ? ` • (${modCount} edited)` : "";
      return `<option value="${idx}" ${idx === state.preview.schoolIdx ? "selected" : ""}>${escapeHtml(name + suffix)}</option>`;
    })
    .join("");
}

function syncTemplateDropdownOptions() {
  const tmplSelect = document.getElementById("previewTemplateSelect");
  const prevBtn = document.getElementById("prevTemplateBtn");
  const nextBtn = document.getElementById("nextTemplateBtn");

  const allTemplates = getOrderedTemplates({ includeDisabledGroups: true });
  if (allTemplates.length === 0) {
    state.preview.templateId = "";
    tmplSelect.disabled = true;
    prevBtn.disabled = true;
    nextBtn.disabled = true;
    tmplSelect.innerHTML = `<option value="">Upload .docx templates first...</option>`;
    return;
  }

  if (!state.templates.has(state.preview.templateId)) {
    state.preview.templateId = allTemplates[0].id;
  }

  const groups = [
    { key: "school", label: "School Package Templates (School/)" },
    { key: "secretary", label: "Secretary Emails (School/Secretary Emails/)" },
    { key: "extra", label: "Additional Custom Templates" },
  ];

  const htmlGroups = [];
  for (const g of groups) {
    const items = allTemplates.filter((t) => t.category === g.key);
    if (items.length === 0) continue;
    const opts = items
      .map(
        (t) =>
          `<option value="${escapeHtml(t.id)}" ${t.id === state.preview.templateId ? "selected" : ""}>${escapeHtml(t.name)}</option>`
      )
      .join("");
    htmlGroups.push(`<optgroup label="${escapeHtml(g.label)}">${opts}</optgroup>`);
  }

  tmplSelect.disabled = false;
  tmplSelect.innerHTML = htmlGroups.join("");
  prevBtn.disabled = allTemplates.length <= 1;
  nextBtn.disabled = allTemplates.length <= 1;
}

function populateEditorInputsList(inputs, row) {
  if (!row) {
    inputs.forEach((inp) => {
      inp.value = "";
      inp.disabled = true;
      inp.closest(".editor-field")?.classList.remove("is-modified");
    });
    return;
  }

  inputs.forEach((inp) => {
    inp.disabled = false;
    const col = inp.getAttribute("data-col");
    const isDate = inp.getAttribute("data-kind") === "date";
    inp.value = isDate ? toIsoDateInputValue(row[col]) : cleanStr(row[col]);
    inp.closest(".editor-field")?.classList.toggle("is-modified", row._modifiedCols.has(col));
  });
}

function populateEditorInputsForActiveSchool() {
  const hasSchools = state.schools.length > 0;
  const noticeEl = document.getElementById("editorNoSchoolNotice");
  const fieldsContainer = document.getElementById("editorFieldsContainer");
  const modBadge = document.getElementById("editorModifiedBadge");
  const resetBtn = document.getElementById("resetSchoolBtn");

  noticeEl.classList.toggle("hidden", hasSchools);
  fieldsContainer.classList.toggle("editor-disabled", !hasSchools);

  const inputs = fieldsContainer.querySelectorAll("[data-col]");
  if (!hasSchools) {
    populateEditorInputsList(inputs, null);
    modBadge.classList.add("hidden");
    resetBtn.classList.add("hidden");
    return;
  }

  const row = state.schools[state.preview.schoolIdx];
  populateEditorInputsList(inputs, row);
  updateEditorModifiedSummary(row);
}

function updateEditorModifiedSummary(row) {
  const modBadge = document.getElementById("editorModifiedBadge");
  const resetBtn = document.getElementById("resetSchoolBtn");
  const modCount = row && row._modifiedCols ? row._modifiedCols.size : 0;

  if (modCount > 0) {
    modBadge.textContent = `${modCount} edited`;
    modBadge.classList.remove("hidden");
    resetBtn.classList.remove("hidden");
  } else {
    modBadge.classList.add("hidden");
    resetBtn.classList.add("hidden");
  }
}

function updateStudioPathBar() {
  const pathBar = document.getElementById("studioPathBar");
  const pathText = document.getElementById("previewOutputPathText");
  const dlBtn = document.getElementById("downloadSinglePreviewBtn");
  const dlPdfBtn = document.getElementById("downloadSinglePreviewPdfBtn");

  const tmpl = state.templates.get(state.preview.templateId);
  if (!tmpl) {
    pathBar.classList.add("hidden");
    dlBtn.disabled = true;
    dlPdfBtn.disabled = true;
    return;
  }

  pathBar.classList.remove("hidden");
  dlBtn.disabled = false;
  dlPdfBtn.disabled = false;

  const row = state.schools[state.preview.schoolIdx] || null;
  const mergeInfo = row ? buildReplacements(row) : null;
  const spec = resolveOutputFileSpec(tmpl, row, mergeInfo);
  if (state.outputFormat === "pdf") {
    pathText.textContent = spec.pdfFullRelPath;
  } else if (state.outputFormat === "both") {
    pathText.textContent = `${spec.fullRelPath}  +  .pdf`;
  } else {
    pathText.textContent = spec.fullRelPath;
  }
}

function renderExtraEditorFieldsForActiveTemplate(analysis) {
  const groupEl = document.getElementById("extraMergeFieldsGroup");
  const listEl = document.getElementById("extraMergeFieldsList");
  if (!groupEl || !listEl) return;

  const extraByCol = new Map();
  for (const item of (analysis && analysis.matched) || []) {
    if (item.isExtra && !extraByCol.has(item.col)) {
      extraByCol.set(item.col, item);
    }
  }

  if (extraByCol.size === 0) {
    groupEl.classList.add("hidden");
    listEl.innerHTML = "";
    return;
  }

  const htmlParts = [];
  for (const { col, token, isDate } of extraByCol.values()) {
    const escapedCol = escapeHtml(col);
    const escapedToken = escapeHtml(token);
    if (isDate) {
      htmlParts.push(
        `<label class="editor-field"><span>${escapedCol} <code>${escapedToken}</code></span><input type="date" data-col="${escapedCol}" data-kind="date" /></label>`
      );
    } else {
      htmlParts.push(
        `<label class="editor-field"><span>${escapedCol} <code>${escapedToken}</code></span><input type="text" data-col="${escapedCol}" placeholder="${escapedCol}" /></label>`
      );
    }
  }

  listEl.innerHTML = htmlParts.join("");
  groupEl.classList.remove("hidden");
  const row = state.schools[state.preview.schoolIdx] || null;
  populateEditorInputsList(listEl.querySelectorAll("[data-col]"), row);
}

async function updateStudioMergeFieldsBar() {
  const barEl = document.getElementById("studioMergeFieldsBar");
  const listEl = document.getElementById("studioMergeFieldsList");
  const extraGroupEl = document.getElementById("extraMergeFieldsGroup");
  const extraListEl = document.getElementById("extraMergeFieldsList");
  if (!barEl || !listEl) return;

  const tmpl = state.templates.get(state.preview.templateId);
  if (!tmpl) {
    barEl.classList.add("hidden");
    listEl.innerHTML = "";
    if (extraGroupEl) extraGroupEl.classList.add("hidden");
    if (extraListEl) extraListEl.innerHTML = "";
    return;
  }

  let placeholders = tmpl.placeholders;
  if (!Array.isArray(placeholders)) {
    try {
      placeholders = await extractPlaceholdersFromDocx(tmpl.buf);
      tmpl.placeholders = placeholders;
    } catch (err) {
      console.error("Failed to inspect template placeholders:", err);
      placeholders = [];
    }
    if (state.preview.templateId !== tmpl.id) return;
  }

  barEl.classList.remove("hidden");

  if (placeholders.length === 0) {
    listEl.innerHTML =
      `<span class="merge-bar-empty">No <code>{{...}}</code> text placeholders in this template</span>`;
    renderExtraEditorFieldsForActiveTemplate({ matched: [], unmatched: [] });
    return;
  }

  const hasExcel = state.schools.length > 0 || state.excelColumns.length > 0;
  if (!hasExcel) {
    const neutralPills = placeholders
      .map(
        (tok) =>
          `<span class="merge-pill merge-pill-neutral"><code>${escapeHtml(tok)}</code></span>`
      )
      .join("");
    listEl.innerHTML = `${neutralPills}<span class="merge-bar-empty">Load Excel to match</span>`;
    renderExtraEditorFieldsForActiveTemplate({ matched: [], unmatched: [] });
    return;
  }

  const row = state.schools[state.preview.schoolIdx] || null;
  const analysis = analyzeTemplateMergeFields(placeholders, row, state.excelColumns);

  const pills = [];
  for (const m of analysis.matched) {
    pills.push(
      `<span class="merge-pill merge-pill-matched" title="Matched to Excel column: ${escapeHtml(m.col)}">✓ <code>${escapeHtml(m.token)}</code></span>`
    );
  }
  for (const u of analysis.unmatched) {
    pills.push(
      `<span class="merge-pill merge-pill-unmatched" title="No matching Excel column found — left untouched in output">⚠ <code>${escapeHtml(u.token)}</code> (no Excel match)</span>`
    );
  }
  listEl.innerHTML = pills.join("");
  renderExtraEditorFieldsForActiveTemplate(analysis);
}

function syncLiveStudioControls({ reloadEditor = true, triggerRender = true } = {}) {
  syncSchoolDropdownOptions();
  syncTemplateDropdownOptions();
  renderTemplateChecklists();
  updatePreviewingRowHighlight();

  const hasTemplate = state.templates.size > 0 && state.templates.has(state.preview.templateId);
  document.getElementById("studioEmptyState").classList.toggle("hidden", hasTemplate);
  document.getElementById("studioWorkspace").classList.toggle("hidden", !hasTemplate);

  if (reloadEditor) {
    populateEditorInputsForActiveSchool();
  }
  updateStudioPathBar();
  updateStudioMergeFieldsBar();

  if (triggerRender && hasTemplate) {
    renderLivePreviewNow();
  }
}

function scheduleLivePreviewRender(delayMs = 130) {
  if (state.preview.debounceTimer) {
    clearTimeout(state.preview.debounceTimer);
  }
  setSyncStatus("rendering", "Updating preview...");
  state.preview.debounceTimer = setTimeout(() => {
    state.preview.debounceTimer = null;
    renderLivePreviewNow();
  }, delayMs);
}

async function renderLivePreviewNow() {
  const tmpl = state.templates.get(state.preview.templateId);
  const renderEl = document.getElementById("docxRenderContainer");
  const styleEl = document.getElementById("docxStyleContainer");
  const docPane = document.getElementById("studioDocPane");

  if (!tmpl || typeof window.docx === "undefined") return;

  const seq = ++state.preview.renderSeq;
  const sameTemplate = state.preview.lastRenderedTemplateId === tmpl.id;
  const savedScrollTop = sameTemplate ? docPane.scrollTop : 0;

  setSyncStatus("rendering", "Rendering Word preview...");

  try {
    const row = state.schools[state.preview.schoolIdx] || null;
    let docBytes;
    if (row) {
      const mergeInfo = buildReplacements(row);
      docBytes = await generateMergedDocx(tmpl.buf, mergeInfo, { previewFast: true });
    } else {
      docBytes = tmpl.buf;
    }

    if (seq !== state.preview.renderSeq) return;

    // Render into off-DOM staging containers first so swapping is flicker-free
    const stagingBody = document.createElement("div");
    const stagingStyle = document.createElement("div");

    await window.docx.renderAsync(docBytes, stagingBody, stagingStyle, {
      className: "docx",
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      renderHeaders: true,
      renderFooters: true,
    });

    if (seq !== state.preview.renderSeq) {
      // Discard stale render's blob URLs immediately
      collectBlobUrlsFromContainers(stagingBody, stagingStyle).forEach((u) => {
        try {
          URL.revokeObjectURL(u);
        } catch (_) {}
      });
      return;
    }

    // Enhance hyperlinks inside rendered preview so they open safely in a new tab
    stagingBody.querySelectorAll("a[href]").forEach((a) => {
      const href = (a.getAttribute("href") || "").trim();
      if (!isSafePreviewHref(href)) {
        a.removeAttribute("href");
        a.removeAttribute("target");
        a.removeAttribute("title");
        return;
      }
      a.setAttribute("target", "_blank");
      a.setAttribute("rel", "noopener noreferrer");
      a.setAttribute("title", `Opens: ${href}`);
    });

    revokeActivePreviewBlobs();
    styleEl.replaceChildren(...stagingStyle.childNodes);
    renderEl.replaceChildren(...stagingBody.childNodes);
    state.preview.activeBlobUrls = collectBlobUrlsFromContainers(renderEl, styleEl);
    state.preview.lastRenderedTemplateId = tmpl.id;

    docPane.scrollTop = savedScrollTop;
    setSyncStatus("ok", row ? "Live merged preview up to date" : "Showing raw template");
  } catch (err) {
    if (seq !== state.preview.renderSeq) return;
    console.error("Live preview render failed:", err);
    setSyncStatus("error", `Preview error: ${err.message || err}`);
  }
}

function handleInlineEditorInput(inputEl) {
  const row = state.schools[state.preview.schoolIdx];
  if (!row) return;

  const col = inputEl.getAttribute("data-col");
  const isDate = inputEl.getAttribute("data-kind") === "date";
  const rawVal = inputEl.value;

  if (isDate) {
    const origIso = toIsoDateInputValue(row._original[col]);
    const nextIso = rawVal.trim();
    if (nextIso === origIso) {
      row[col] = row._original[col];
      row._modifiedCols.delete(col);
    } else {
      row[col] = nextIso || null;
      row._modifiedCols.add(col);
    }
  } else {
    const origStr = cleanStr(row._original[col]);
    const nextStr = cleanStr(rawVal);
    if (nextStr === origStr) {
      row[col] = row._original[col];
      row._modifiedCols.delete(col);
    } else {
      row[col] = rawVal;
      row._modifiedCols.add(col);
    }
  }

  inputEl.closest(".editor-field")?.classList.toggle("is-modified", row._modifiedCols.has(col));
  updateEditorModifiedSummary(row);
  refreshSingleSchoolTableRow(state.preview.schoolIdx);
  syncSchoolDropdownOptions();
  updateStudioPathBar();
  scheduleLivePreviewRender(130);
}

function resetActiveSchoolOverrides() {
  const row = state.schools[state.preview.schoolIdx];
  if (!row || !row._original) return;

  for (const col of Array.from(row._modifiedCols)) {
    row[col] = row._original[col];
  }
  row._modifiedCols.clear();

  populateEditorInputsForActiveSchool();
  refreshSingleSchoolTableRow(state.preview.schoolIdx);
  syncSchoolDropdownOptions();
  updateStudioPathBar();
  renderLivePreviewNow();
}

const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const PDF_MIME = "application/pdf";

// ---------------- Client-Side PDF Export Engine ----------------

function computeSafePageSlices(sec, secRect, fullPagePx) {
  const secHeightPx = Math.max(1, Math.ceil(sec.scrollHeight || secRect.height || fullPagePx));
  if (secHeightPx <= fullPagePx + 12) {
    return [{ startY: 0, endY: secHeightPx, topPadPt: 0 }];
  }

  // Collect vertical intervals of individual text lines and images so page breaks never cut through them
  const atomicRanges = [];
  sec.querySelectorAll("img, span").forEach((el) => {
    for (const r of Array.from(el.getClientRects())) {
      if (r.height > 1 && r.width > 1) {
        atomicRanges.push({
          top: r.top - secRect.top,
          bottom: r.bottom - secRect.top,
        });
      }
    }
  });

  const bottomMarginPx = Math.round(fullPagePx * (44 / 792));
  const contTopMarginPt = 40;
  const contTopMarginPx = Math.round(fullPagePx * (contTopMarginPt / 792));

  const slices = [];
  let curY = 0;
  let pageIndex = 0;

  while (curY < secHeightPx - 6) {
    const topPadPt = pageIndex === 0 ? 0 : contTopMarginPt;
    const maxSlicePx =
      pageIndex === 0
        ? fullPagePx - bottomMarginPx
        : fullPagePx - contTopMarginPx - bottomMarginPx;

    let targetEnd = curY + maxSlicePx;
    if (targetEnd >= secHeightPx - 6) {
      slices.push({ startY: curY, endY: secHeightPx, topPadPt });
      break;
    }

    // Snap upward above any text line or image straddling safeEnd (iterate until stable)
    let safeEnd = targetEnd;
    let adjusted = true;
    while (adjusted) {
      adjusted = false;
      for (const item of atomicRanges) {
        const itemHeight = item.bottom - item.top;
        if (
          itemHeight < maxSlicePx * 0.82 &&
          item.top > curY + 24 &&
          item.top < safeEnd &&
          item.bottom > safeEnd - 2
        ) {
          const nextEnd = Math.floor(item.top - 3);
          if (nextEnd < safeEnd) {
            safeEnd = nextEnd;
            adjusted = true;
          }
        }
      }
    }

    if (safeEnd <= curY + 24) {
      safeEnd = targetEnd;
    }

    slices.push({ startY: curY, endY: safeEnd, topPadPt });
    curY = safeEnd;
    pageIndex++;
  }

  return slices;
}

async function generatePdfFromDocxBytes(docxBytes) {
  if (typeof window.html2canvas === "undefined" || !window.jspdf || !window.jspdf.jsPDF) {
    throw new Error("PDF libraries (html2canvas / jsPDF) are not loaded.");
  }

  const hostEl = document.createElement("div");
  hostEl.style.cssText =
    "position:fixed;left:-12000px;top:0;width:816px;background:#ffffff;color:#000000;z-index:-1;pointer-events:none;";
  const styleHost = document.createElement("div");
  const bodyHost = document.createElement("div");
  hostEl.appendChild(styleHost);
  hostEl.appendChild(bodyHost);
  document.body.appendChild(hostEl);

  try {
    await window.docx.renderAsync(docxBytes, bodyHost, styleHost, {
      className: "docx",
      inWrapper: false,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      useBase64URL: true,
      renderHeaders: true,
      renderFooters: true,
    });

    const sections = Array.from(bodyHost.querySelectorAll("section.docx"));
    const targetSections = sections.length > 0 ? sections : [bodyHost];

    for (const sec of targetSections) {
      sec.style.overflow = "visible";
      sec.style.height = "auto";
      sec.style.background = "#ffffff";
    }

    if (document.fonts && document.fonts.ready) {
      try {
        await document.fonts.ready;
      } catch (_) {}
    }

    const imgs = Array.from(bodyHost.querySelectorAll("img"));
    await Promise.all(
      imgs.map(async (img) => {
        if (!img.complete) {
          await new Promise((resolve) => {
            img.addEventListener("load", resolve, { once: true });
            img.addEventListener("error", resolve, { once: true });
          });
        }
        if (typeof img.decode === "function") {
          try {
            await img.decode();
          } catch (_) {}
        }
      })
    );

    const { jsPDF } = window.jspdf;
    const pdf = new jsPDF({
      orientation: "portrait",
      unit: "pt",
      format: "letter",
      compress: true,
    });

    let isFirstPdfPage = true;
    const renderScale = 2;

    for (const sec of targetSections) {
      const secRect = sec.getBoundingClientRect();
      const secWidthPx = Math.max(1, Math.round(secRect.width || 816));
      const secHeightPx = Math.max(1, Math.ceil(sec.scrollHeight || secRect.height || 1056));
      const ptPerPx = 612 / secWidthPx;
      const fullPagePx = Math.round(792 / ptPerPx);

      // Measure hyperlink bounding boxes in section-local CSS pixels
      const linkRects = [];
      sec.querySelectorAll("a[href]").forEach((a) => {
        const url = (a.getAttribute("href") || "").trim();
        if (!url || url.startsWith("#") || !/^(https?:\/\/|mailto:)/i.test(url)) return;
        for (const r of Array.from(a.getClientRects())) {
          if (r.width > 0 && r.height > 0) {
            linkRects.push({
              url,
              xPx: r.left - secRect.left,
              yPx: r.top - secRect.top,
              wPx: r.width,
              hPx: r.height,
            });
          }
        }
      });

      const slices = computeSafePageSlices(sec, secRect, fullPagePx);
      const fullCanvas = await window.html2canvas(sec, {
        scale: renderScale,
        backgroundColor: "#ffffff",
        useCORS: true,
        logging: false,
        width: secWidthPx,
        height: secHeightPx,
        windowWidth: secWidthPx,
      });

      for (const slice of slices) {
        const sliceHeightPx = Math.max(1, slice.endY - slice.startY);
        if (!isFirstPdfPage) {
          pdf.addPage("letter", "portrait");
        }
        isFirstPdfPage = false;

        const sliceCanvas = document.createElement("canvas");
        sliceCanvas.width = Math.round(secWidthPx * renderScale);
        sliceCanvas.height = Math.round(sliceHeightPx * renderScale);
        const ctx = sliceCanvas.getContext("2d");
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
        ctx.drawImage(
          fullCanvas,
          0,
          Math.round(slice.startY * renderScale),
          sliceCanvas.width,
          sliceCanvas.height,
          0,
          0,
          sliceCanvas.width,
          sliceCanvas.height
        );

        const imgDataUrl = sliceCanvas.toDataURL("image/jpeg", 0.92);
        const sliceHeightPt = Math.min(792 - slice.topPadPt, sliceHeightPx * ptPerPx);
        pdf.addImage(imgDataUrl, "JPEG", 0, slice.topPadPt, 612, sliceHeightPt, undefined, "FAST");

        // Overlay clickable PDF hyperlink annotations for links on this page slice
        for (const lk of linkRects) {
          const midY = lk.yPx + lk.hPx / 2;
          if (midY >= slice.startY && midY <= slice.endY) {
            const xPt = lk.xPx * ptPerPx;
            const yPt = slice.topPadPt + (lk.yPx - slice.startY) * ptPerPx;
            const wPt = lk.wPx * ptPerPx;
            const hPt = lk.hPx * ptPerPx;
            pdf.link(xPt, yPt, wPt, hPt, { url: lk.url });
          }
        }
      }
    }

    return new Uint8Array(pdf.output("arraybuffer"));
  } finally {
    collectBlobUrlsFromContainers(bodyHost, styleHost).forEach((u) => {
      try {
        URL.revokeObjectURL(u);
      } catch (_) {}
    });
    hostEl.remove();
  }
}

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

function openStudioForSchoolAndTemplate(schoolIdx, templateId = null) {
  if (typeof schoolIdx === "number" && schoolIdx >= 0 && schoolIdx < state.schools.length) {
    state.preview.schoolIdx = schoolIdx;
  }
  if (templateId && state.templates.has(templateId)) {
    state.preview.templateId = templateId;
  }
  syncLiveStudioControls({ reloadEditor: true, triggerRender: true });
  document.getElementById("liveStudioSection").scrollIntoView({ behavior: "smooth", block: "start" });
}

// ---------------- Batch Generation & Output Actions ----------------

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
    for (const { row, schoolIdx } of selectedEntries) {
      const mergeInfo = buildReplacements(row);
      const uniqueFolderName = allocateUniqueFolderName(mergeInfo.safeSchoolName, usedFoldersLower);
      const schoolFolderZip = masterZip.folder(uniqueFolderName);
      const schoolFiles = [];

      for (const tmpl of templates) {
        progressText.textContent = `Merging ${mergeInfo.schoolName} — ${tmpl.name}...`;
        const docxBytes = await generateMergedDocx(tmpl.buf, mergeInfo, {
          previewFast: !includeDocx,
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
    updateGenerateButtonState();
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
    document.getElementById("docxRenderContainer").replaceChildren();
    document.getElementById("docxStyleContainer").replaceChildren();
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
    document.getElementById("docxRenderContainer").classList.toggle("fit-width", state.preview.fitWidth);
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
