/* KHC Communication Merge Studio — Excel Workbook Parsing & Normalization */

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
    if (coord.r < minR) minR = coord.r;
    if (coord.r > maxR) maxR = coord.r;
    if (coord.c < minC) minC = coord.c;
    if (coord.c > maxC) maxC = coord.c;
  }
  if (maxR < 0 || maxC < 0) return null;
  return { s: { r: minR, c: minC }, e: { r: maxR, c: maxC } };
}

function findSchoolNameHeaderRow(sheet, bounds = null) {
  const range = bounds || getPopulatedSheetBounds(sheet);
  if (!range) return null;
  const maxRow = Math.min(range.e.r, range.s.r + 5);
  for (let r = range.s.r; r <= maxRow; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      if (!cell || cell.v === undefined || cell.v === null) continue;
      if (normalizeMergeKey(normalizeHeaderText(cell.v)) === "schoolname") {
        return r;
      }
    }
  }
  return null;
}

function findHeaderRowIndex(sheet, bounds = null) {
  const range = bounds || getPopulatedSheetBounds(sheet);
  if (!range) return 0;
  const found = findSchoolNameHeaderRow(sheet, range);
  return found !== null ? found : range.s.r;
}

function isSheetHidden(workbook, sheetIndex) {
  const meta =
    workbook &&
    workbook.Workbook &&
    workbook.Workbook.Sheets &&
    workbook.Workbook.Sheets[sheetIndex];
  return Boolean(meta && meta.Hidden);
}

function selectWorksheetForMerge(workbook) {
  const names = workbook.SheetNames || [];
  // 1. Prefer visible "Comms" tab (primary tracker tab), then hidden "Comms"
  const commsVisible = names.find(
    (n, idx) => n.trim().toLowerCase() === "comms" && !isSheetHidden(workbook, idx)
  );
  if (commsVisible) return commsVisible;
  const commsExact = names.find((n) => n.trim().toLowerCase() === "comms");
  if (commsExact) return commsExact;

  // 2. Next prefer visible "Comms Mail Merge" (legacy standalone workbook), then hidden
  const mergeVisible = names.find(
    (n, idx) => n.trim().toLowerCase() === "comms mail merge" && !isSheetHidden(workbook, idx)
  );
  if (mergeVisible) return mergeVisible;
  const mergeExact = names.find((n) => n.trim().toLowerCase() === "comms mail merge");
  if (mergeExact) return mergeExact;

  // 3. Otherwise pick the first visible sheet containing a "School Name" header
  for (let i = 0; i < names.length; i++) {
    if (isSheetHidden(workbook, i)) continue;
    const sheet = workbook.Sheets[names[i]];
    if (findSchoolNameHeaderRow(sheet) !== null) {
      return names[i];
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

function parseExcelWorkbook(buffer) {
  const workbook = XLSX.read(buffer, { type: "array", raw: true, cellDates: false, cellNF: true });
  const selectedSheetName = selectWorksheetForMerge(workbook);
  const sheet = workbook.Sheets[selectedSheetName];
  const bounds = getPopulatedSheetBounds(sheet);
  const headerRowIdx = findHeaderRowIndex(sheet, bounds);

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

  return {
    selectedSheetName,
    orderedHeaders,
    detectedDateCols,
    normalizedRows,
  };
}
