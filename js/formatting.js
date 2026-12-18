/* KHC Communication Merge Studio — Constants & Formatting Helpers */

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
  "Comms Email",
  "Volunteer Name",
  "Volunteer Email",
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
  datecommsplan: "Date: Comms Plan",
  dateahaledkickoffreminder: "Date: AHA Led Kickoff Reminder",
  dateschoolledkickoffreminder: "Date: School Led Kickoff Reminder",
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

function isMissing(rawValue) {
  if (rawValue === null || rawValue === undefined) return true;
  if (typeof rawValue === "number" && Number.isNaN(rawValue)) return true;
  return false;
}

function cleanStr(rawValue) {
  if (isMissing(rawValue)) return "";
  return String(rawValue).replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
}

function escapeHtml(inputString) {
  return String(inputString)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

const HTTP_HOST_RE = /^(?:[a-z0-9-]+\.)+[a-z]{2,}(?:[:/?#]|$)/i;

function normalizeHttpUrl(rawValue) {
  // Treat numeric/string "0" as empty (Excel blank-formula artifact)
  if (rawValue === 0) return "";
  const trimmedUrl = cleanStr(rawValue);
  if (!trimmedUrl || trimmedUrl === "0" || /[\s\x00-\x1f]/.test(trimmedUrl)) return "";
  if (/^https?:\/\//i.test(trimmedUrl)) {
    const afterScheme = trimmedUrl.replace(/^https?:\/\//i, "");
    return HTTP_HOST_RE.test(afterScheme) ? trimmedUrl : "";
  }
  // Reject non-HTTP(S) URI schemes (javascript:, data:, vbscript:, file:, etc.)
  if (/^[a-z][a-z0-9+.-]*:/i.test(trimmedUrl)) return "";
  const stripped = trimmedUrl.replace(/^\/+/, "");
  return HTTP_HOST_RE.test(stripped) ? `https://${stripped}` : "";
}

function isSafePreviewHref(href) {
  return /^(https?:\/\/|mailto:|#)/i.test(String(href || "").trim());
}

function formatIncentives(rawValue) {
  if (rawValue === 0) return "";
  const text = cleanStr(rawValue);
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

function parseExcelSerialDate(serialNumber) {
  // Reject Excel epoch/blank-formula serials (0 = 1899-12-30, 1 = 1899-12-31, 2 = 1900-01-01)
  if (serialNumber <= 2) return null;
  const parsed = XLSX.SSF.parse_date_code(serialNumber);
  if (parsed && parsed.y > 1900 && parsed.m && parsed.d) {
    return { y: parsed.y, m: parsed.m, d: parsed.d };
  }
  return null;
}

function isValidDateParts(parts) {
  if (!parts || parts.y <= 1900 || parts.m < 1 || parts.m > 12 || parts.d < 1) {
    return false;
  }
  const maxDay = new Date(parts.y, parts.m, 0).getDate();
  return parts.d <= maxDay;
}

function parseExcelDateParts(dateValue) {
  const parts = parseRawExcelDateParts(dateValue);
  return isValidDateParts(parts) ? parts : null;
}

function parseRawExcelDateParts(dateValue) {
  if (isMissing(dateValue)) return null;

  if (typeof dateValue === "number") {
    return parseExcelSerialDate(dateValue);
  }

  if (dateValue instanceof Date && !Number.isNaN(dateValue.getTime())) {
    if (dateValue.getFullYear() <= 1900) return null;
    return {
      y: dateValue.getFullYear(),
      m: dateValue.getMonth() + 1,
      d: dateValue.getDate(),
    };
  }

  const trimmedText = String(dateValue).trim();
  if (!trimmedText) return null;

  // ISO YYYY-MM-DD (avoid UTC shift)
  const isoDateMatch = trimmedText.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (isoDateMatch) {
    const year = Number(isoDateMatch[1]);
    if (year <= 1900) return null;
    return { y: year, m: Number(isoDateMatch[2]), d: Number(isoDateMatch[3]) };
  }

  // US M/D/YYYY or M-D-YYYY
  const usDateMatch = trimmedText.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
  if (usDateMatch) {
    const year = usDateMatch[3].length === 2 ? 2000 + Number(usDateMatch[3]) : Number(usDateMatch[3]);
    if (year <= 1900) return null;
    return { y: year, m: Number(usDateMatch[1]), d: Number(usDateMatch[2]) };
  }

  // Pure numeric Excel serial stored as string
  if (/^\d+(\.\d+)?$/.test(trimmedText)) {
    return parseExcelSerialDate(Number(trimmedText));
  }

  // Only fall back to native Date parsing when the string looks like a calendar date
  // (contains a month name or numeric date separator) so strings like "Email 1" don't parse as Jan 01.
  if (/(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|\d+\s*[\/\-]\s*\d+)/i.test(trimmedText)) {
    const fallback = new Date(trimmedText);
    if (!Number.isNaN(fallback.getTime()) && fallback.getFullYear() > 1900) {
      return {
        y: fallback.getFullYear(),
        m: fallback.getMonth() + 1,
        d: fallback.getDate(),
      };
    }
  }
  return null;
}

function toIsoDateInputValue(dateValue) {
  const parts = parseExcelDateParts(dateValue);
  if (!parts) return "";
  const yearText = String(parts.y).padStart(4, "0");
  const monthText = String(parts.m).padStart(2, "0");
  const dayText = String(parts.d).padStart(2, "0");
  return `${yearText}-${monthText}-${dayText}`;
}

function formatDateText(dateValue) {
  const parts = parseExcelDateParts(dateValue);
  if (!parts) return "";
  return `${MONTHS_SHORT[parts.m - 1]} ${String(parts.d).padStart(2, "0")}`;
}

function formatDateFilename(dateValue) {
  const parts = parseExcelDateParts(dateValue);
  if (!parts) return "";
  return `${MONTHS_SHORT[parts.m - 1]}${String(parts.d).padStart(2, "0")}`;
}

function sanitizeFilename(name) {
  const cleaned = String(name || "")
    .replace(/[\x00-\x1f<>:"/\\|?*]/g, "")
    .replace(/[. ]+$/, "")
    .trim();
  if (!cleaned) return "";
  return cleaned.replace(/^(con|prn|aux|nul|com[1-9]|lpt[1-9])(?=\.|$)/i, "$1_");
}

function normalizeMergeKey(name) {
  return String(name || "")
    .replace(/^\{\{|\}\}$/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "");
}

function isValidEmailAddress(emailAddress) {
  const trimmedAddress = cleanStr(emailAddress);
  return Boolean(
    trimmedAddress && /^[^\s@<>,"';]+@(?:[a-z0-9-]+\.)+[a-z]{2,}$/i.test(trimmedAddress)
  );
}

function parseEmailAddressList(raw) {
  const text = cleanStr(raw);
  if (!text) return { valid: [], invalid: [] };
  const valid = [];
  const invalid = [];
  const seenLower = new Set();

  for (const part of text.split(/[;,]+/)) {
    let token = part.trim();
    if (!token) continue;
    const angleMatch = token.match(/<([^<>]+)>/);
    if (angleMatch) {
      token = angleMatch[1].trim();
    }
    if (isValidEmailAddress(token)) {
      const lower = token.toLowerCase();
      if (!seenLower.has(lower)) {
        seenLower.add(lower);
        valid.push(token);
      }
    } else {
      invalid.push(part.trim());
    }
  }
  return { valid, invalid };
}

function getLocalTimeZoneName() {
  try {
    return Intl.DateTimeFormat().resolvedOptions().timeZone || "Local";
  } catch (_) {
    return "Local";
  }
}

function normalizeTimeHHMM(rawTime, fallback = "08:00") {
  const trimmed = String(rawTime || "").trim();
  return /^(?:[01]\d|2[0-3]):[0-5]\d$/.test(trimmed) ? trimmed : fallback;
}

function buildUtcIsoFromLocalDateAndTime(isoDate, timeHHMM = "08:00", nowMs = Date.now()) {
  const normalizedTime = normalizeTimeHHMM(timeHHMM, "08:00");
  const normalizedDate = toIsoDateInputValue(isoDate);
  if (!normalizedDate) {
    return {
      utcIso: null,
      localLabel: "",
      isPast: false,
      isoDate: "",
      timeHHMM: normalizedTime,
    };
  }

  const [year, month, day] = normalizedDate.split("-").map(Number);
  const [hours, minutes] = normalizedTime.split(":").map(Number);
  const localDate = new Date(year, month - 1, day, hours, minutes, 0, 0);
  const utcIso = localDate.toISOString().replace(/\.\d{3}Z$/, "Z");
  const timeZoneName = getLocalTimeZoneName();

  return {
    utcIso,
    localLabel: `${normalizedDate} ${normalizedTime} (${timeZoneName})`,
    isPast: localDate.getTime() <= nowMs,
    isoDate: normalizedDate,
    timeHHMM: normalizedTime,
  };
}

function isDateColumn(columnName, value, excelDateColumns = null) {
  if (!columnName) return false;
  if (CORE_DATE_COLUMNS.has(columnName)) return true;
  if (excelDateColumns && excelDateColumns.has(columnName)) return true;
  if (/\bdate\b/i.test(columnName)) return true;
  if (value instanceof Date && !Number.isNaN(value.getTime())) return true;
  return false;
}

function formatMergeColumnValue(columnName, value, excelDateColumns = null) {
  const normalizedKey = normalizeMergeKey(columnName);
  if (normalizedKey === "incentives") return formatIncentives(value);
  if (normalizedKey === "friendlyurl" || normalizedKey === "googledrivefolderlink") {
    return normalizeHttpUrl(value);
  }
  if (isDateColumn(columnName, value, excelDateColumns)) return formatDateText(value);
  return cleanStr(value);
}

function buildNormalizedLookupFromMap(textMap) {
  const map = Object.create(null);
  if (!textMap) return map;
  for (const [key, value] of Object.entries(textMap)) {
    if (!key) continue;
    const normalizedKey = normalizeMergeKey(key);
    if (!normalizedKey) continue;
    if (!(normalizedKey in map)) {
      map[normalizedKey] = {
        value: value == null ? "" : String(value),
        isIncentives: normalizedKey === "incentives",
      };
    }
  }
  return map;
}

function buildReplacements(row, excelDateColumns = null) {
  const dateColumns = excelDateColumns || (row && row._dateCols) || null;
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

  const seenNormalizedTextMapKeys = new Set(
    Object.keys(textMap).map((placeholderKey) => normalizeMergeKey(placeholderKey)).filter(Boolean)
  );
  const normalizedMap = Object.create(null);

  // Dynamically populate from every non-internal column present on the row
  for (const [columnName, rawValue] of Object.entries(row || {})) {
    if (!columnName || columnName.startsWith("_")) continue;
    const normalizedKey = normalizeMergeKey(columnName);
    if (!normalizedKey) continue;
    const formatted = formatMergeColumnValue(columnName, rawValue, dateColumns);
    normalizedMap[normalizedKey] = {
      col: columnName,
      value: formatted,
      isIncentives: normalizedKey === "incentives",
    };

    // Expose extra columns in textMap under a canonical {{NoSpaces}} key too
    if (!seenNormalizedTextMapKeys.has(normalizedKey)) {
      seenNormalizedTextMapKeys.add(normalizedKey);
      textMap[`{{${columnName.replace(/\s+/g, "")}}}`] = formatted;
    }
  }

  // Register legacy aliases only when not shadowing an exact Excel column
  for (const [normalizedAlias, targetColumn] of Object.entries(MERGE_KEY_ALIASES)) {
    const normalizedTarget = normalizeMergeKey(targetColumn);
    if (
      targetColumn in (row || {}) &&
      normalizedTarget &&
      normalizedTarget in normalizedMap &&
      !(normalizedAlias in normalizedMap)
    ) {
      normalizedMap[normalizedAlias] = {
        col: targetColumn,
        value: normalizedMap[normalizedTarget].value,
        isIncentives: false,
      };
    }
  }

  // Ensure any hardcoded textMap entries (for rows missing some columns) still exist
  for (const [key, value] of Object.entries(textMap)) {
    const normalizedKey = normalizeMergeKey(key);
    if (normalizedKey && !(normalizedKey in normalizedMap)) {
      normalizedMap[normalizedKey] = {
        col: null,
        value: value == null ? "" : String(value),
        isIncentives: normalizedKey === "incentives",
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
