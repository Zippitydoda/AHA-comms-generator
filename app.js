/* KHC Communication Merge Studio — Browser port of amnada.py */

const EXPECTED_TEMPLATES = [
  { name: "SCHOOL - Email 1 - Mth00.docx", dateCol: "Save the Date" },
  { name: "SCHOOL - Email 2 - Mth00.docx", dateCol: "Kickoff Date" },
  { name: "SCHOOL - Email 3 - Mth00.docx", dateCol: "Mid Event" },
  { name: "SCHOOL - Email 4 - Mth00.docx", dateCol: "Last Chance" },
  { name: "SCHOOL - Staff Email - Mon00.docx", dateCol: "Save the Date" },
  { name: "SCHOOL - Kickoff Reminder.docx", dateCol: null },
  { name: "SCHOOL - FY27 Social Media.docx", dateCol: null },
  { name: "SCHOOL - FY27 Communication Plan.docx", dateCol: null },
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

const MONTHS_SHORT = [
  "Jan", "Feb", "Mar", "Apr", "May", "Jun",
  "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
];

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_NS = "http://www.w3.org/XML/1998/namespace";

// Application State
const state = {
  schools: [],           // Parsed school row objects + { selected: true }
  templates: new Map(),  // Map<filename, ArrayBuffer>
  generatedSchools: [],  // [{ schoolName, folderName, files: [{ name, bytes }] }]
  allZipBlob: null,
};

// ---------------- Formatting Helpers (1:1 with amnada.py) ----------------

function isMissing(val) {
  if (val === null || val === undefined) return true;
  if (typeof val === "number" && Number.isNaN(val)) return true;
  return false;
}

function cleanStr(val) {
  if (isMissing(val)) return "";
  return String(val).replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
}

function formatIncentives(val) {
  const text = cleanStr(val);
  if (!text) return "";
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
    const parsed = XLSX.SSF.parse_date_code(val);
    if (parsed && parsed.y && parsed.m && parsed.d) {
      return { y: parsed.y, m: parsed.m, d: parsed.d };
    }
    return null;
  }

  if (val instanceof Date && !Number.isNaN(val.getTime())) {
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
    return { y: Number(iso[1]), m: Number(iso[2]), d: Number(iso[3]) };
  }

  // US M/D/YYYY or M-D-YYYY
  const us = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
  if (us) {
    const yr = us[3].length === 2 ? 2000 + Number(us[3]) : Number(us[3]);
    return { y: yr, m: Number(us[1]), d: Number(us[2]) };
  }

  // Pure numeric Excel serial stored as string
  if (/^\d+(\.\d+)?$/.test(s)) {
    const parsed = XLSX.SSF.parse_date_code(Number(s));
    if (parsed && parsed.y && parsed.m && parsed.d) {
      return { y: parsed.y, m: parsed.m, d: parsed.d };
    }
  }

  const fallback = new Date(s);
  if (!Number.isNaN(fallback.getTime())) {
    return {
      y: fallback.getFullYear(),
      m: fallback.getMonth() + 1,
      d: fallback.getDate(),
    };
  }
  return null;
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
  return name.replace(/[<>:"/\\|?*]/g, "").trim();
}

function buildReplacements(row) {
  const schoolName = cleanStr(row["School Name"]);
  const friendlyUrl = cleanStr(row["Friendly URL"]);
  const driveLink = cleanStr(row["Google Drive Folder Link"]);

  return {
    schoolName,
    safeSchoolName: sanitizeFilename(schoolName),
    friendlyUrl,
    driveLink,
    textMap: {
      "{{SchoolName}}": schoolName,
      "{{VolunteerName}}": cleanStr(row["Volunteer Name"]),
      "{{CommsName}}": cleanStr(row["Comms Name"]),
      "{{COMMSNAME}}": cleanStr(row["Comms Name"]),
      "{{FriendlyURL}}": friendlyUrl,
      "{{KickoffDate}}": formatDateText(row["Kickoff Date"]),
      "{{DonationsDueDate}}": formatDateText(row["Donations Due Date"]),
      "{{Incentives}}": formatIncentives(row["Incentives"]),
      "{{GoogleDriveFolderLink}}": driveLink,
      "{{SaveTheDate}}": formatDateText(row["Save the Date"]),
      "{{SaveTheDateDate}}": formatDateText(row["Save the Date Teacher Date"]),
      "{{SaveTheDateTeacherDate}}": formatDateText(row["Save the Date Teacher Date"]),
      "{{MidEvent}}": formatDateText(row["Mid Event"]),
      "{{MidEventDate}}": formatDateText(row["Mid Event Teacher Date"]),
      "{{MidEventTeacherDate}}": formatDateText(row["Mid Event Teacher Date"]),
      "{{LastChance}}": formatDateText(row["Last Chance"]),
      "{{LastChanceDate}}": formatDateText(row["Last Chance Teacher Date"]),
      "{{LastChanceTeacherDate}}": formatDateText(row["Last Chance Teacher Date"]),
    },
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
  // Preserve <w:rPr> formatting; remove text/break/tab children
  const toRemove = [];
  for (let child = runEl.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === 1 && child.localName === "rPr") continue;
    toRemove.push(child);
  }
  for (const node of toRemove) {
    runEl.removeChild(node);
  }

  if (!newText) return;

  const segments = newText.split("\n");
  for (let idx = 0; idx < segments.length; idx++) {
    if (idx > 0) {
      const brEl = xmlDoc.createElementNS(W_NS, "w:br");
      runEl.appendChild(brEl);
    }
    const seg = segments[idx];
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

function getDirectChildRuns(parentEl) {
  const runs = [];
  for (let child = parentEl.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === 1 && child.namespaceURI === W_NS && child.localName === "r") {
      runs.push(child);
    }
  }
  return runs;
}

function replaceInRuns(xmlDoc, runs, replacements) {
  if (!runs || runs.length === 0) return;

  for (const [key, value] of Object.entries(replacements)) {
    if (!key) continue;
    let searchFrom = 0;

    while (true) {
      const runTexts = runs.map(getRunText);
      const fullText = runTexts.join("");
      const matchStart = fullText.indexOf(key, searchFrom);
      if (matchStart === -1) break;
      const matchEnd = matchStart + key.length;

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

      let replacementValue = value;
      if (
        key === "{{Incentives}}" &&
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
}

function replaceTextInXmlString(xmlString, textMap) {
  const prologMatch = xmlString.match(/^<\?xml[^?]*\?>\s*/);
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlString, "application/xml");

  const paragraphs = xmlDoc.getElementsByTagNameNS(W_NS, "p");
  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];
    replaceInRuns(xmlDoc, getDirectChildRuns(p), textMap);

    // Also inspect runs inside <w:hyperlink> elements
    for (let child = p.firstChild; child; child = child.nextSibling) {
      if (child.nodeType === 1 && child.namespaceURI === W_NS && child.localName === "hyperlink") {
        replaceInRuns(xmlDoc, getDirectChildRuns(child), textMap);
      }
    }
  }

  let serialized = new XMLSerializer().serializeToString(xmlDoc);
  if (prologMatch && !serialized.startsWith("<?xml")) {
    serialized = prologMatch[0] + serialized;
  }
  return serialized;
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

async function generateMergedDocx(templateBuffer, mergeInfo) {
  const zip = await JSZip.loadAsync(templateBuffer);

  // Replace text in document.xml + any headers/footers
  const xmlTargets = Object.keys(zip.files).filter((p) =>
    /^word\/(document|header\d*|footer\d*)\.xml$/i.test(p)
  );
  for (const xmlPath of xmlTargets) {
    const originalXml = await zip.file(xmlPath).async("string");
    const updatedXml = replaceTextInXmlString(originalXml, mergeInfo.textMap);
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

  return zip.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
}

function getDateColumnForTemplate(templateName) {
  const match = EXPECTED_TEMPLATES.find(
    (t) => t.name.toLowerCase() === templateName.toLowerCase()
  );
  if (match) return match.dateCol;
  if (/email\s*1/i.test(templateName) || /staff\s*email/i.test(templateName)) return "Save the Date";
  if (/email\s*2/i.test(templateName)) return "Kickoff Date";
  if (/email\s*3/i.test(templateName)) return "Mid Event";
  if (/email\s*4/i.test(templateName)) return "Last Chance";
  return null;
}

// ---------------- Excel & File Ingestion ----------------

function parseExcelBuffer(buffer, fileName) {
  const workbook = XLSX.read(buffer, { type: "array", raw: true, cellDates: false });
  const firstSheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[firstSheetName];
  const rawRows = XLSX.utils.sheet_to_json(sheet, { defval: null, raw: true });

  // Trim column headers cleanly
  const normalizedRows = rawRows.map((r) => {
    const cleanRow = {};
    for (const [k, v] of Object.entries(r)) {
      cleanRow[k.trim()] = v;
    }
    return cleanRow;
  });

  // Filter out empty / blank School Name rows
  const validSchools = normalizedRows
    .filter((r) => !isMissing(r["School Name"]) && cleanStr(r["School Name"]) !== "")
    .map((r) => ({ ...r, _selected: true }));

  // Check missing columns
  const presentCols = new Set();
  for (const r of normalizedRows) {
    Object.keys(r).forEach((k) => presentCols.add(k));
  }
  const missingCols = REQUIRED_EXCEL_COLUMNS.filter((c) => !presentCols.has(c));

  state.schools = validSchools;

  document.getElementById("excelFileName").textContent = fileName;
  document.getElementById("excelMeta").textContent =
    `Sheet: "${firstSheetName}" · ${validSchools.length} school${validSchools.length === 1 ? "" : "s"} found`;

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
    statusEl.textContent = `Loaded ${validSchools.length} school${validSchools.length === 1 ? "" : "s"} — all 14 merge columns verified.`;
  }

  renderSchoolsTable();
  updateGenerateButtonState();
}

function shouldIgnorePath(relativePath) {
  const parts = relativePath.replace(/\\/g, "/").split("/");
  const base = parts[parts.length - 1];
  if (!base || base.startsWith("~$") || base.startsWith(".")) return true;
  // Ignore __MACOSX or existing Output directory if user drops the whole project folder
  return parts.some(
    (seg) => seg.toLowerCase() === "output" || seg === "__MACOSX"
  );
}

async function ingestFilesList(fileEntries) {
  // fileEntries: Array<{ file: File, path: string }>
  let excelCandidate = null;

  for (const { file, path } of fileEntries) {
    if (shouldIgnorePath(path)) continue;
    const lower = file.name.toLowerCase();

    if (lower.endsWith(".zip")) {
      await ingestZipArchive(file);
      continue;
    }

    if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) {
      // Prefer "Comms Merge.xlsx" if multiple xlsx files exist
      if (!excelCandidate || lower.includes("comms merge")) {
        excelCandidate = file;
      }
    } else if (lower.endsWith(".docx")) {
      const buf = await file.arrayBuffer();
      state.templates.set(file.name, buf);
    }
  }

  if (excelCandidate) {
    const buf = await excelCandidate.arrayBuffer();
    parseExcelBuffer(buf, excelCandidate.name);
  }

  renderTemplateChecklist();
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
      state.templates.set(baseName, buf);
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

// ---------------- UI Rendering ----------------

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function renderTemplateChecklist() {
  const listEl = document.getElementById("templateChecklist");
  const badgeEl = document.getElementById("templateCountBadge");
  const clearBtn = document.getElementById("clearTemplatesBtn");

  // Case-insensitive lookup map
  const loadedByLower = new Map();
  for (const key of state.templates.keys()) {
    loadedByLower.set(key.toLowerCase(), key);
  }

  let matchedStandard = 0;
  const htmlItems = [];

  for (const exp of EXPECTED_TEMPLATES) {
    const foundKey = loadedByLower.get(exp.name.toLowerCase());
    if (foundKey) matchedStandard++;
    const shortLabel = exp.name.replace(/^SCHOOL - /i, "");
    htmlItems.push(`
      <li class="template-item ${foundKey ? "loaded" : ""}" title="${escapeHtml(exp.name)}">
        <span class="check-dot">${foundKey ? "✓" : "•"}</span>
        <span class="t-name">${escapeHtml(shortLabel)}</span>
      </li>
    `);
  }

  // Show any extra uploaded .docx templates
  const expectedSet = new Set(EXPECTED_TEMPLATES.map((t) => t.name.toLowerCase()));
  for (const key of state.templates.keys()) {
    if (!expectedSet.has(key.toLowerCase())) {
      htmlItems.push(`
        <li class="template-item extra" title="${escapeHtml(key)}">
          <span class="check-dot">+</span>
          <span class="t-name">${escapeHtml(key)}</span>
        </li>
      `);
    }
  }

  listEl.innerHTML = htmlItems.join("");
  badgeEl.textContent = `${matchedStandard} / ${EXPECTED_TEMPLATES.length} ready`;
  badgeEl.classList.toggle("all-ready", matchedStandard === EXPECTED_TEMPLATES.length);
  clearBtn.classList.toggle("hidden", state.templates.size === 0);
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

  tbody.innerHTML = state.schools
    .map((row, idx) => {
      const schoolName = cleanStr(row["School Name"]);
      const volunteer = cleanStr(row["Volunteer Name"]);
      const comms = cleanStr(row["Comms Name"]);
      const bullets = formatIncentives(row["Incentives"]);
      const bulletCount = bullets ? bullets.split("\n").length : 0;
      const friendlyUrl = cleanStr(row["Friendly URL"]);
      const driveUrl = cleanStr(row["Google Drive Folder Link"]);

      return `
        <tr>
          <td class="col-check">
            <input type="checkbox" class="school-row-check" data-idx="${idx}" ${row._selected ? "checked" : ""} aria-label="Select ${escapeHtml(schoolName)}" />
          </td>
          <td>
            <div class="school-title">${escapeHtml(schoolName)}</div>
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
        </tr>
      `;
    })
    .join("");

  syncSelectedSchoolsCount();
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
  const templateCount = state.templates.size;
  const btn = document.getElementById("generateBtn");
  const label = document.getElementById("generateBtnLabel");

  btn.disabled = selectedCount === 0 || templateCount === 0;
  if (selectedCount > 0 && templateCount > 0) {
    const totalDocs = selectedCount * templateCount;
    label.textContent = `Generate ${totalDocs} Document${totalDocs === 1 ? "" : "s"}`;
  } else {
    label.textContent = "Generate Documents";
  }
}

// ---------------- Generation & Output Actions ----------------

function orderedTemplateEntries() {
  const lowerMap = new Map();
  for (const [name, buf] of state.templates.entries()) {
    lowerMap.set(name.toLowerCase(), { name, buf });
  }

  const ordered = [];
  const used = new Set();

  for (const exp of EXPECTED_TEMPLATES) {
    const found = lowerMap.get(exp.name.toLowerCase());
    if (found) {
      ordered.push({ name: exp.name, buf: found.buf, dateCol: exp.dateCol });
      used.add(exp.name.toLowerCase());
    }
  }

  for (const [lower, item] of lowerMap.entries()) {
    if (!used.has(lower)) {
      ordered.push({
        name: item.name,
        buf: item.buf,
        dateCol: getDateColumnForTemplate(item.name),
      });
    }
  }

  return ordered;
}

async function runGeneration() {
  const selectedSchools = state.schools.filter((s) => s._selected);
  const templates = orderedTemplateEntries();
  if (selectedSchools.length === 0 || templates.length === 0) return;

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

  const totalTasks = selectedSchools.length * templates.length;
  let completed = 0;

  const masterZip = new JSZip();
  const generatedSchools = [];

  try {
    for (const row of selectedSchools) {
      const mergeInfo = buildReplacements(row);
      const schoolFolderZip = masterZip.folder(mergeInfo.safeSchoolName);
      const schoolFiles = [];

      for (const tmpl of templates) {
        progressText.textContent = `Merging ${mergeInfo.schoolName} — ${tmpl.name}...`;
        const docxBytes = await generateMergedDocx(tmpl.buf, mergeInfo);

        let outputName = tmpl.name.replace(/SCHOOL/g, mergeInfo.safeSchoolName);
        if (tmpl.dateCol) {
          const fileDate = formatDateFilename(row[tmpl.dateCol]);
          if (fileDate) {
            outputName = outputName.replace(/Mth00/g, fileDate).replace(/Mon00/g, fileDate);
          }
        }

        schoolFolderZip.file(outputName, docxBytes);
        schoolFiles.push({ name: outputName, bytes: docxBytes });

        completed++;
        const pct = Math.round((completed / totalTasks) * 100);
        progressFill.style.width = `${pct}%`;
        progressCount.textContent = `${pct}%`;
      }

      generatedSchools.push({
        schoolName: mergeInfo.schoolName,
        folderName: mergeInfo.safeSchoolName,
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
    progressText.textContent = `Completed ${completed} documents across ${generatedSchools.length} school folder${generatedSchools.length === 1 ? "" : "s"}.`;
  } catch (err) {
    console.error(err);
    progressText.textContent = `Error during generation: ${err.message || err}`;
  } finally {
    updateGenerateButtonState();
  }
}

function renderOutputSection() {
  const summaryEl = document.getElementById("outputSummaryText");
  const listEl = document.getElementById("outputSchoolsList");
  const saveFolderBtn = document.getElementById("saveToFolderBtn");

  const totalFiles = state.generatedSchools.reduce((sum, s) => sum + s.files.length, 0);
  summaryEl.textContent = `Generated ${totalFiles} Word document${totalFiles === 1 ? "" : "s"} organized into ${state.generatedSchools.length} school folder${state.generatedSchools.length === 1 ? "" : "s"}.`;

  if (typeof window.showDirectoryPicker === "function") {
    saveFolderBtn.classList.remove("hidden");
  }

  listEl.innerHTML = state.generatedSchools
    .map(
      (school, sIdx) => `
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
        <ul class="file-list">
          ${school.files
            .map(
              (f, fIdx) => `
              <li class="file-row">
                <span class="file-row-name" title="${escapeHtml(f.name)}">${escapeHtml(f.name)}</span>
                <button type="button" class="btn btn-ghost btn-sm download-single-docx" data-sidx="${sIdx}" data-fidx="${fIdx}">
                  Download
                </button>
              </li>
            `
            )
            .join("")}
        </ul>
      </div>
    `
    )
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
      for (const f of school.files) {
        try {
          const fileHandle = await schoolDirHandle.getFileHandle(f.name, { create: true });
          const writable = await fileHandle.createWritable();
          await writable.write(f.bytes);
          await writable.close();
          writtenCount++;
        } catch (fileErr) {
          skipped.push(`${school.folderName}/${f.name}`);
        }
      }
    }

    banner.classList.remove("hidden", "status-ok", "status-warn");
    if (skipped.length > 0) {
      banner.classList.add("status-warn");
      banner.textContent = `Saved ${writtenCount} files to "${rootDirHandle.name}". Skipped ${skipped.length} locked file(s) (close in Word to overwrite): ${skipped.join(", ")}`;
    } else {
      banner.classList.add("status-ok");
      banner.textContent = `Saved all ${writtenCount} documents into school subfolders inside "${rootDirHandle.name}".`;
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
    const entries = await readDroppedItems(e.dataTransfer);
    await onDropEntries(entries);
  });
}

function initApp() {
  if (typeof window.XLSX === "undefined" || typeof window.JSZip === "undefined") {
    const statusEl = document.getElementById("excelStatus");
    statusEl.classList.remove("hidden");
    statusEl.classList.add("status-err");
    statusEl.textContent =
      "Required libraries (SheetJS / JSZip) could not be loaded from vendor/. Verify vendor/xlsx.full.min.js and vendor/jszip.min.js are present.";
    return;
  }

  renderTemplateChecklist();

  // Quick Load inputs
  document.getElementById("projectFolderInput").addEventListener("change", async (e) => {
    const files = Array.from(e.target.files || []).map((f) => ({
      file: f,
      path: f.webkitRelativePath || f.name,
    }));
    await ingestFilesList(files);
    e.target.value = "";
  });

  document.getElementById("zipBundleInput").addEventListener("change", async (e) => {
    const f = e.target.files && e.target.files[0];
    if (f) {
      await ingestZipArchive(f);
      renderTemplateChecklist();
      updateGenerateButtonState();
    }
    e.target.value = "";
  });

  // Individual Excel input
  document.getElementById("excelInput").addEventListener("change", async (e) => {
    const f = e.target.files && e.target.files[0];
    if (f) {
      parseExcelBuffer(await f.arrayBuffer(), f.name);
    }
    e.target.value = "";
  });

  // Individual Templates inputs
  document.getElementById("templatesInput").addEventListener("change", async (e) => {
    const files = Array.from(e.target.files || []).map((f) => ({ file: f, path: f.name }));
    await ingestFilesList(files);
    e.target.value = "";
  });

  document.getElementById("templatesFolderInput").addEventListener("change", async (e) => {
    const files = Array.from(e.target.files || []).map((f) => ({
      file: f,
      path: f.webkitRelativePath || f.name,
    }));
    await ingestFilesList(files);
    e.target.value = "";
  });

  document.getElementById("clearTemplatesBtn").addEventListener("click", () => {
    state.templates.clear();
    renderTemplateChecklist();
    updateGenerateButtonState();
  });

  // Drag-and-drop zones
  wireDropzone(document.getElementById("bundleDropzone"), ingestFilesList);
  wireDropzone(document.getElementById("excelDropzone"), ingestFilesList);
  wireDropzone(document.getElementById("templatesDropzone"), ingestFilesList);

  // School selection checkboxes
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

  // Generate button
  document.getElementById("generateBtn").addEventListener("click", runGeneration);

  // Output download buttons
  document.getElementById("downloadAllZipBtn").addEventListener("click", () => {
    if (state.allZipBlob) {
      triggerBlobDownload(state.allZipBlob, "KHC_Communications_Output.zip");
    }
  });

  document.getElementById("saveToFolderBtn").addEventListener("click", saveDirectlyToFolder);

  document.getElementById("outputSchoolsList").addEventListener("click", async (e) => {
    const singleBtn = e.target.closest(".download-single-docx");
    if (singleBtn) {
      const sIdx = Number(singleBtn.dataset.sidx);
      const fIdx = Number(singleBtn.dataset.fidx);
      const fileObj = state.generatedSchools[sIdx]?.files[fIdx];
      if (fileObj) {
        const blob = new Blob([fileObj.bytes], {
          type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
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
          folder.file(f.name, f.bytes);
        }
        const blob = await z.generateAsync({ type: "blob", compression: "DEFLATE" });
        triggerBlobDownload(blob, `${school.folderName}.zip`);
      }
    }
  });
}

document.addEventListener("DOMContentLoaded", initApp);
