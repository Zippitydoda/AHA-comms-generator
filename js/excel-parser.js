/* KHC Communication Merge Studio — Excel Workbook Parsing & Normalization */

function normalizeHeaderText(rawText) {
  return String(rawText || "").replace(/\s+/g, " ").trim();
}

function resolveCanonicalHeader(rawHeader) {
  const cleaned = normalizeHeaderText(rawHeader);
  if (!cleaned) return "";
  const normalizedHeader = normalizeMergeKey(cleaned);
  return COMMS_HEADER_TO_CANONICAL[normalizedHeader] || cleaned;
}

function isPopulatedCell(cell) {
  return Boolean(
    cell &&
      cell.t !== "e" &&
      cell.v !== undefined &&
      cell.v !== null &&
      cell.v !== ""
  );
}

function getPopulatedSheetBounds(sheet) {
  if (!sheet || !XLSX.utils || !XLSX.utils.decode_cell) return null;
  let minRow = Infinity;
  let maxRow = -1;
  let minColumn = Infinity;
  let maxColumn = -1;
  for (const key of Object.keys(sheet)) {
    if (key.startsWith("!")) continue;
    const cell = sheet[key];
    if (!isPopulatedCell(cell)) continue;
    const cellCoordinates = XLSX.utils.decode_cell(key);
    if (cellCoordinates.r < minRow) minRow = cellCoordinates.r;
    if (cellCoordinates.r > maxRow) maxRow = cellCoordinates.r;
    if (cellCoordinates.c < minColumn) minColumn = cellCoordinates.c;
    if (cellCoordinates.c > maxColumn) maxColumn = cellCoordinates.c;
  }
  if (maxRow < 0 || maxColumn < 0) return null;
  return { s: { r: minRow, c: minColumn }, e: { r: maxRow, c: maxColumn } };
}

function findSchoolNameHeaderRow(sheet, bounds = null) {
  const range = bounds || getPopulatedSheetBounds(sheet);
  if (!range) return null;
  const maxRow = Math.min(range.e.r, range.s.r + 5);
  for (let rowIndex = range.s.r; rowIndex <= maxRow; rowIndex++) {
    for (let columnIndex = range.s.c; columnIndex <= range.e.c; columnIndex++) {
      const cell = sheet[XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex })];
      if (!isPopulatedCell(cell)) continue;
      if (normalizeMergeKey(normalizeHeaderText(cell.v)) === "schoolname") {
        return rowIndex;
      }
    }
  }
  return null;
}

function readHeaderColumns(sheet, headerRowIndex, bounds = null) {
  const range = bounds || getPopulatedSheetBounds(sheet);
  if (!range) return { colDefs: [], orderedHeaders: [] };
  const columnDefinitions = [];
  const seenCanonical = new Set();
  for (let columnIndex = range.s.c; columnIndex <= range.e.c; columnIndex++) {
    const cell = sheet[XLSX.utils.encode_cell({ r: headerRowIndex, c: columnIndex })];
    if (!isPopulatedCell(cell)) continue;
    const rawHeader = normalizeHeaderText(cell.v);
    if (!rawHeader) continue;
    const canonical = resolveCanonicalHeader(rawHeader);
    columnDefinitions.push({ c: columnIndex, rawHeader, canonical });
    seenCanonical.add(canonical);
  }
  return { colDefs: columnDefinitions, orderedHeaders: Array.from(seenCanonical) };
}

function findHeaderRowIndex(sheet, bounds = null) {
  const range = bounds || getPopulatedSheetBounds(sheet);
  if (!range) return 0;
  const found = findSchoolNameHeaderRow(sheet, range);
  return found !== null ? found : range.s.r;
}

function isSheetHidden(workbook, sheetIndex) {
  const sheetMetadata =
    workbook &&
    workbook.Workbook &&
    workbook.Workbook.Sheets &&
    workbook.Workbook.Sheets[sheetIndex];
  return Boolean(sheetMetadata && sheetMetadata.Hidden);
}

function findWorksheetByName(workbook, targetLower) {
  const names = workbook.SheetNames || [];
  const matchesTarget = (name) => name.trim().toLowerCase() === targetLower;
  return (
    names.find((name, sheetIndex) => matchesTarget(name) && !isSheetHidden(workbook, sheetIndex)) ||
    names.find(matchesTarget) ||
    null
  );
}

function selectWorksheetForMerge(workbook) {
  // 1. Prefer "Comms" (primary tracker tab), then "Comms Mail Merge" (legacy standalone workbook)
  const preferred =
    findWorksheetByName(workbook, "comms") ||
    findWorksheetByName(workbook, "comms mail merge");
  if (preferred) return preferred;

  const names = workbook.SheetNames || [];

  // 2. Otherwise pick the first visible sheet containing a "School Name" header
  for (let i = 0; i < names.length; i++) {
    if (isSheetHidden(workbook, i)) continue;
    if (findSchoolNameHeaderRow(workbook.Sheets[names[i]]) !== null) {
      return names[i];
    }
  }

  // 3. Fallback to first visible sheet, or first sheet
  const firstVisible = names.find((_, sheetIndex) => !isSheetHidden(workbook, sheetIndex));
  return firstVisible || names[0];
}

function detectExcelDateColumns(sheet, headerMeta, headerRowIndex = 0, bounds = null) {
  const range = bounds || getPopulatedSheetBounds(sheet);
  const { colDefs, orderedHeaders: headers } =
    headerMeta || readHeaderColumns(sheet, headerRowIndex, range);

  const dateColumns = new Set();
  for (const headerName of headers) {
    if (CORE_DATE_COLUMNS.has(headerName) || /\bdate\b/i.test(headerName)) {
      dateColumns.add(headerName);
    }
  }
  if (!range) return dateColumns;

  for (let rowIndex = headerRowIndex + 1; rowIndex <= range.e.r; rowIndex++) {
    for (const { c: columnIndex, canonical: header } of colDefs) {
      if (dateColumns.has(header)) continue;
      const cellAddress = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
      const cell = sheet[cellAddress];
      if (!isPopulatedCell(cell)) continue;
      if (cell.t === "d") {
        dateColumns.add(header);
      } else if (
        cell.t === "n" &&
        cell.z &&
        XLSX.SSF &&
        typeof XLSX.SSF.is_date === "function" &&
        XLSX.SSF.is_date(cell.z)
      ) {
        dateColumns.add(header);
      }
    }
  }

  return dateColumns;
}

function readRowsFromSheet(sheet, headerRowIndex, dateColumns, bounds = null, headerMeta = null) {
  const range = bounds || getPopulatedSheetBounds(sheet);
  if (!range) return { headers: [], rows: [] };

  const { colDefs, orderedHeaders } = headerMeta || readHeaderColumns(sheet, headerRowIndex, range);

  // Determine which columns are non-numeric (text/contact/URL/incentives) so formula-blank 0s are cleaned
  const nonNumericColumns = new Set(CORE_TEXT_OR_LINK_COLUMNS);
  for (let rowIndex = headerRowIndex + 1; rowIndex <= range.e.r; rowIndex++) {
    for (const { c: columnIndex, canonical } of colDefs) {
      if (nonNumericColumns.has(canonical)) continue;
      const cell = sheet[XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex })];
      if (cell && cell.t === "s" && String(cell.v || "").trim() !== "") {
        nonNumericColumns.add(canonical);
      }
    }
  }

  const rows = [];

  for (let rowIndex = headerRowIndex + 1; rowIndex <= range.e.r; rowIndex++) {
    const rowData = {};
    for (const headerName of orderedHeaders) {
      rowData[headerName] = null;
    }

    let hasAnyValue = false;
    for (const { c: columnIndex, canonical } of colDefs) {
      const cell = sheet[XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex })];
      if (!isPopulatedCell(cell)) {
        continue;
      }

      let cellValue = cell.v;
      const isDateField = dateColumns.has(canonical);

      // Clean Excel blank-formula artifacts: 0 or 12/30/1899 / 12/31/1899
      if (isDateField && typeof cellValue === "number" && cellValue <= 2) {
        cellValue = null;
      } else if (cell.f && cellValue === 0 && (nonNumericColumns.has(canonical) || isDateField)) {
        cellValue = null;
      } else if (
        CORE_TEXT_OR_LINK_COLUMNS.has(canonical) &&
        (cellValue === 0 || String(cellValue).trim() === "0")
      ) {
        cellValue = null;
      }

      if (cellValue !== null) {
        hasAnyValue = true;
        // Don't overwrite a populated canonical value with an empty/duplicate column
        if (rowData[canonical] === null || rowData[canonical] === "") {
          rowData[canonical] = cellValue;
        }
      }
    }

    if (hasAnyValue) {
      Object.defineProperty(rowData, "_dateCols", {
        value: dateColumns,
        enumerable: false,
        writable: true,
        configurable: true,
      });
      rows.push(rowData);
    }
  }

  return { headers: orderedHeaders, rows };
}

function parseExcelWorkbook(buffer) {
  const workbook = XLSX.read(buffer, { type: "array", raw: true, cellDates: false, cellNF: true });
  const selectedSheetName = selectWorksheetForMerge(workbook);
  const sheet = workbook.Sheets[selectedSheetName];
  const bounds = getPopulatedSheetBounds(sheet);
  const headerRowIndex = findHeaderRowIndex(sheet, bounds);
  const headerMeta = readHeaderColumns(sheet, headerRowIndex, bounds);
  const detectedDateColumns = detectExcelDateColumns(sheet, headerMeta, headerRowIndex, bounds);
  const { headers: orderedHeaders, rows: normalizedRows } = readRowsFromSheet(
    sheet,
    headerRowIndex,
    detectedDateColumns,
    bounds,
    headerMeta
  );

  return {
    selectedSheetName,
    orderedHeaders,
    detectedDateCols: detectedDateColumns,
    normalizedRows,
  };
}
