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

function isMissing(val) {
  if (val === null || val === undefined) return true;
  if (typeof val === "number" && Number.isNaN(val)) return true;
  return false;
}

function cleanStr(val) {
  if (isMissing(val)) return "";
  return String(val).replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function normalizeHttpUrl(val) {
  if (val === 0) return "";
  const s = cleanStr(val);
  if (!s || s === "0" || /[\s\x00-\x1f]/.test(s)) return "";
  if (/^https?:\/\//i.test(s)) {
    return /^https?:\/\/(?:[a-z0-9-]+\.)+[a-z]{2,}(?:[:/?#]|$)/i.test(s) ? s : "";
  }
  // Reject non-HTTP(S) URI schemes (javascript:, data:, vbscript:, file:, etc.)
  if (/^[a-z][a-z0-9+.-]*:/i.test(s)) return "";
  const stripped = s.replace(/^\/+/, "");
  if (!/^(?:[a-z0-9-]+\.)+[a-z]{2,}(?:[:/?#]|$)/i.test(stripped)) return "";
  return `https://${stripped}`;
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

function parseExcelSerialDate(num) {
  // Reject Excel epoch/blank-formula serials (0 = 1899-12-30, 1 = 1899-12-31, 2 = 1900-01-01)
  if (num <= 2) return null;
  const parsed = XLSX.SSF.parse_date_code(num);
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

function parseExcelDateParts(val) {
  const parts = parseRawExcelDateParts(val);
  return isValidDateParts(parts) ? parts : null;
}

function parseRawExcelDateParts(val) {
  if (isMissing(val)) return null;

  if (typeof val === "number") {
    return parseExcelSerialDate(val);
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
    return parseExcelSerialDate(Number(s));
  }

  // Only fall back to native Date parsing when the string looks like a calendar date
  // (contains a month name or numeric date separator) so strings like "Email 1" don't parse as Jan 01.
  if (/(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|\d+\s*[\/\-]\s*\d+)/i.test(s)) {
    const fallback = new Date(s);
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

function toIsoDateInputValue(val) {
  const parts = parseExcelDateParts(val);
  if (!parts) return "";
  const y = String(parts.y).padStart(4, "0");
  const m = String(parts.m).padStart(2, "0");
  const d = String(parts.d).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function formatDateText(val) {
  const parts = parseExcelDateParts(val);
  if (!parts) return "";
  return `${MONTHS_SHORT[parts.m - 1]} ${String(parts.d).padStart(2, "0")}`;
}

function formatDateFilename(val) {
  const parts = parseExcelDateParts(val);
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

function isValidEmailAddress(addr) {
  const s = cleanStr(addr);
  return Boolean(s && /^[^\s@<>,"';]+@(?:[a-z0-9-]+\.)+[a-z]{2,}$/i.test(s));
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

function buildUtcIsoFromLocalDateAndTime(isoDate, timeHHMM = "08:00", nowMs = Date.now()) {
  const normTime = /^(?:[01]\d|2[0-3]):[0-5]\d$/.test(String(timeHHMM || "").trim())
    ? String(timeHHMM).trim()
    : "08:00";
  const normDate = toIsoDateInputValue(isoDate);
  if (!normDate) {
    return {
      utcIso: null,
      localLabel: "",
      isPast: false,
      isoDate: "",
      timeHHMM: normTime,
    };
  }

  const [y, m, d] = normDate.split("-").map(Number);
  const [hh, mm] = normTime.split(":").map(Number);
  const localDt = new Date(y, m - 1, d, hh, mm, 0, 0);
  const utcIso = localDt.toISOString().replace(/\.\d{3}Z$/, "Z");
  const tzName = getLocalTimeZoneName();

  return {
    utcIso,
    localLabel: `${normDate} ${normTime} (${tzName})`,
    isPast: localDt.getTime() <= nowMs,
    isoDate: normDate,
    timeHHMM: normTime,
  };
}

function isDateColumn(colName, val, excelDateColumns = null) {
  if (!colName) return false;
  if (CORE_DATE_COLUMNS.has(colName)) return true;
  if (excelDateColumns && excelDateColumns.has(colName)) return true;
  if (/\bdate\b/i.test(colName)) return true;
  if (val instanceof Date && !Number.isNaN(val.getTime())) return true;
  return false;
}

function collectBlobUrlsFromContainers(...containers) {
  const urls = new Set();
  for (const container of containers) {
    if (!container) continue;
    if (typeof container.querySelectorAll === "function") {
      container.querySelectorAll("[src], image").forEach((el) => {
        const src =
          el.getAttribute("src") ||
          el.getAttribute("href") ||
          el.getAttribute("xlink:href") ||
          "";
        if (src.startsWith("blob:")) urls.add(src);
      });
    }
    const text = container.textContent || "";
    const matches = text.matchAll(/blob:[^)"'\s]+/g);
    for (const m of matches) {
      urls.add(m[0]);
    }
  }
  return Array.from(urls);
}

function formatMergeColumnValue(colName, val, excelDateColumns = null) {
  const norm = normalizeMergeKey(colName);
  if (norm === "incentives") return formatIncentives(val);
  if (norm === "friendlyurl" || norm === "googledrivefolderlink") {
    return normalizeHttpUrl(val);
  }
  if (isDateColumn(colName, val, excelDateColumns)) return formatDateText(val);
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

function buildReplacements(row, excelDateColumns = null) {
  const dateCols = excelDateColumns || (row && row._dateCols) || null;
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
    const formatted = formatMergeColumnValue(colName, rawVal, dateCols);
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
        value: formatMergeColumnValue(targetCol, row[targetCol], dateCols),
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
