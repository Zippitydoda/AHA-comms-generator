/* KHC Communication Merge Studio — OpenXML (.docx) Merge Engine */

const WORD_XML_NAMESPACE = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_NAMESPACE = "http://www.w3.org/XML/1998/namespace";
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const DOCX_TEXT_XML_RE = /^word\/(document|header\d*|footer\d*)\.xml$/i;
const DOCX_RELS_RE = /^word\/_rels\/.*\.rels$/i;
const MERGE_TOKEN_RE = /\{\{[^{}]+\}\}/g;
const HYPERLINK_PLACEHOLDER_TARGETS = {
  friendlyUrl: "https://replace-me",
  driveLink: "https://replace-google-folder",
};

function getXmlAttr(element, namespaceUri, prefix, localName) {
  return (
    element.getAttributeNS(namespaceUri, localName) ||
    element.getAttribute(`${prefix}:${localName}`) ||
    ""
  );
}

function getWAttr(element, localName) {
  return getXmlAttr(element, WORD_XML_NAMESPACE, "w", localName);
}

function isDividerLine(text) {
  return /^[-—–_]{3,}$/.test(String(text || "").trim());
}

function assertNoXmlParseError(xmlDocument) {
  if (xmlDocument && typeof xmlDocument.getElementsByTagName === "function") {
    const errors = xmlDocument.getElementsByTagName("parsererror");
    if (errors && errors.length > 0) {
      throw new Error("Invalid OpenXML content in Word template.");
    }
  }
}

function sanitizeSymbolElements(xmlDocument) {
  const symbolElements = xmlDocument.getElementsByTagNameNS(WORD_XML_NAMESPACE, "sym");
  for (let i = 0; i < symbolElements.length; i++) {
    const symbolElement = symbolElements[i];
    const charCode =
      symbolElement.getAttributeNS(WORD_XML_NAMESPACE, "char") ??
      symbolElement.getAttribute("w:char") ??
      symbolElement.getAttribute("char");
    if (charCode !== null && !/^[0-9a-fA-F]{1,6}$/.test(String(charCode).trim())) {
      if (typeof symbolElement.removeAttributeNS === "function") {
        symbolElement.removeAttributeNS(WORD_XML_NAMESPACE, "char");
      }
      if (typeof symbolElement.removeAttribute === "function") {
        symbolElement.removeAttribute("w:char");
        symbolElement.removeAttribute("char");
      } else {
        symbolElement.setAttribute("w:char", "");
      }
    }
  }
}

function serializeXmlWithProlog(xmlDocument, originalXml) {
  const prologMatch = originalXml.match(/^<\?xml[^?]*\?>\s*/);
  const serialized = new XMLSerializer().serializeToString(xmlDocument);
  if (prologMatch && !serialized.startsWith("<?xml")) {
    return prologMatch[0] + serialized;
  }
  return serialized;
}

function getRunText(runElement) {
  let extractedText = "";
  for (let child = runElement.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    const localTagName = child.localName;
    if (localTagName === "t") {
      extractedText += child.textContent || "";
    } else if (localTagName === "br" || localTagName === "cr") {
      const breakTypeAttribute = getWAttr(child, "type");
      if (!breakTypeAttribute || breakTypeAttribute === "textWrapping") {
        extractedText += "\n";
      }
    } else if (localTagName === "tab") {
      extractedText += "\t";
    }
  }
  return extractedText;
}

function setRunText(xmlDocument, runElement, newText) {
  // Preserve <w:rPr> and non-text children (<w:drawing>, <w:fldChar>, page breaks, etc.);
  // only remove text, tab, and textWrapping break children, remembering where text belonged.
  const toRemove = [];
  let anchorNode = null;
  let seenTextChild = false;

  for (let child = runElement.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    const localTagName = child.localName;
    const breakType = localTagName === "br" ? getWAttr(child, "type") : "";
    const isRemovableTextNode =
      localTagName === "t" ||
      localTagName === "cr" ||
      localTagName === "tab" ||
      (localTagName === "br" && (!breakType || breakType === "textWrapping"));

    if (isRemovableTextNode) {
      seenTextChild = true;
      toRemove.push(child);
    } else if (seenTextChild && !anchorNode && localTagName !== "rPr") {
      anchorNode = child;
    }
  }
  for (const node of toRemove) {
    runElement.removeChild(node);
  }

  if (!newText) return;

  const insertRunChild = (node) => {
    if (anchorNode && typeof runElement.insertBefore === "function") {
      runElement.insertBefore(node, anchorNode);
    } else {
      runElement.appendChild(node);
    }
  };

  const lines = newText.split("\n");
  for (let lineIndex = 0; lineIndex < lines.length; lineIndex++) {
    if (lineIndex > 0) {
      insertRunChild(xmlDocument.createElementNS(WORD_XML_NAMESPACE, "w:br"));
    }
    const tabParts = lines[lineIndex].split("\t");
    for (let tabIndex = 0; tabIndex < tabParts.length; tabIndex++) {
      if (tabIndex > 0) {
        insertRunChild(xmlDocument.createElementNS(WORD_XML_NAMESPACE, "w:tab"));
      }
      const segment = tabParts[tabIndex];
      if (segment.length > 0) {
        const textElement = xmlDocument.createElementNS(WORD_XML_NAMESPACE, "w:t");
        if (/^\s|\s$/.test(segment) || segment.includes("  ")) {
          textElement.setAttributeNS(XML_NAMESPACE, "xml:space", "preserve");
        }
        textElement.textContent = segment;
        insertRunChild(textElement);
      }
    }
  }
}

function getDirectChildRuns(parentElement) {
  const runs = [];
  for (let child = parentElement.firstChild; child; child = child.nextSibling) {
    if (
      child.nodeType === 1 &&
      child.namespaceURI === WORD_XML_NAMESPACE &&
      child.localName === "r"
    ) {
      runs.push(child);
    }
  }
  return runs;
}

function forEachParagraphRunGroup(xmlDocument, callback) {
  const paragraphs = xmlDocument.getElementsByTagNameNS(WORD_XML_NAMESPACE, "p");
  for (let i = 0; i < paragraphs.length; i++) {
    const paragraphElement = paragraphs[i];
    callback(getDirectChildRuns(paragraphElement));

    // Inspect runs inside <w:hyperlink>, <w:sdtContent>, <w:smartTag>, <w:ins>
    for (let child = paragraphElement.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1 || child.namespaceURI !== WORD_XML_NAMESPACE) continue;
      if (
        child.localName === "hyperlink" ||
        child.localName === "smartTag" ||
        child.localName === "ins"
      ) {
        callback(getDirectChildRuns(child));
      } else if (child.localName === "sdt") {
        const sdtContents = child.getElementsByTagNameNS(WORD_XML_NAMESPACE, "sdtContent");
        for (let contentIndex = 0; contentIndex < sdtContents.length; contentIndex++) {
          callback(getDirectChildRuns(sdtContents[contentIndex]));
        }
      }
    }
  }
}

function findRunSpanForRange(runTexts, matchStart, matchEnd) {
  let currentPosition = 0;
  let firstRunIndex = null;
  let lastRunIndex = null;
  let firstOffset = 0;
  let lastOffset = 0;

  for (let i = 0; i < runTexts.length; i++) {
    const runStart = currentPosition;
    const runEnd = currentPosition + runTexts[i].length;
    if (firstRunIndex === null && runEnd > matchStart) {
      firstRunIndex = i;
      firstOffset = matchStart - runStart;
    }
    if (runStart < matchEnd) {
      lastRunIndex = i;
      lastOffset = matchEnd - runStart;
    }
    currentPosition = runEnd;
    if (currentPosition >= matchEnd) break;
  }

  if (firstRunIndex === null || lastRunIndex === null) return null;
  return { firstRunIndex, lastRunIndex, firstOffset, lastOffset };
}

function spliceRunsWithReplacement(xmlDocument, runs, runTexts, span, replacementValue) {
  const { firstRunIndex, lastRunIndex, firstOffset, lastOffset } = span;
  if (firstRunIndex === lastRunIndex) {
    const text = runTexts[firstRunIndex];
    setRunText(
      xmlDocument,
      runs[firstRunIndex],
      text.slice(0, firstOffset) + replacementValue + text.slice(lastOffset)
    );
    return;
  }

  setRunText(
    xmlDocument,
    runs[firstRunIndex],
    runTexts[firstRunIndex].slice(0, firstOffset) + replacementValue
  );
  for (let i = firstRunIndex + 1; i < lastRunIndex; i++) {
    setRunText(xmlDocument, runs[i], "");
  }
  setRunText(xmlDocument, runs[lastRunIndex], runTexts[lastRunIndex].slice(lastOffset));
}

function replaceInRuns(xmlDocument, runs, replacements, normalizedMap = null) {
  if (!runs || runs.length === 0) return;

  const lookup = normalizedMap || buildNormalizedLookupFromMap(replacements);
  if (!lookup || Object.keys(lookup).length === 0) return;

  const tokenRegex = new RegExp(MERGE_TOKEN_RE.source, "g");
  let searchFrom = 0;
  let runTexts = runs.map(getRunText);
  let fullText = runTexts.join("");

  while (true) {
    tokenRegex.lastIndex = searchFrom;
    const match = tokenRegex.exec(fullText);
    if (!match) break;

    const rawToken = match[0];
    const matchStart = match.index;
    const matchEnd = matchStart + rawToken.length;
    const normalizedKey = normalizeMergeKey(rawToken);
    const entry = normalizedKey ? lookup[normalizedKey] : null;

    if (!entry) {
      // Leave unmatched {{...}} tags untouched so typos stand out
      searchFrom = matchEnd;
      continue;
    }

    const span = findRunSpanForRange(runTexts, matchStart, matchEnd);
    if (!span) break;

    let replacementValue = entry.value;
    if (
      entry.isIncentives &&
      replacementValue &&
      fullText.slice(0, matchStart).trim() &&
      !fullText.slice(0, matchStart).endsWith("\n")
    ) {
      replacementValue = "\n" + replacementValue;
    }

    spliceRunsWithReplacement(xmlDocument, runs, runTexts, span, replacementValue);
    searchFrom = matchStart + replacementValue.length;
    runTexts = runs.map(getRunText);
    fullText = runTexts.join("");
  }
}

function replaceTextInXmlString(xmlString, textMap, normalizedMap = null) {
  const xmlDocument = new DOMParser().parseFromString(xmlString, "application/xml");
  assertNoXmlParseError(xmlDocument);
  sanitizeSymbolElements(xmlDocument);
  const lookup = normalizedMap || buildNormalizedLookupFromMap(textMap);

  forEachParagraphRunGroup(xmlDocument, (runs) => {
    replaceInRuns(xmlDocument, runs, textMap, lookup);
  });

  return serializeXmlWithProlog(xmlDocument, xmlString);
}

function extractPlaceholdersFromXmlString(xmlString, foundSet, foundList) {
  const parser = new DOMParser();
  const xmlDocument = parser.parseFromString(xmlString, "application/xml");
  assertNoXmlParseError(xmlDocument);

  forEachParagraphRunGroup(xmlDocument, (runs) => {
    if (!runs || runs.length === 0) return;
    const text = runs.map(getRunText).join("");
    const matches = text.match(MERGE_TOKEN_RE);
    if (!matches) return;
    for (const token of matches) {
      const key = token.trim();
      if (!foundSet.has(key)) {
        foundSet.add(key);
        foundList.push(key);
      }
    }
  });
}

async function extractPlaceholdersFromDocx(templateBuffer) {
  const zip = await JSZip.loadAsync(templateBuffer);
  const xmlTargets = Object.keys(zip.files).filter((archivePath) =>
    DOCX_TEXT_XML_RE.test(archivePath)
  );
  const foundSet = new Set();
  const foundList = [];
  for (const xmlPath of xmlTargets) {
    const xmlContent = await zip.file(xmlPath).async("string");
    extractPlaceholdersFromXmlString(xmlContent, foundSet, foundList);
  }
  return foundList;
}

function analyzeTemplateMergeFields(
  placeholders,
  row = null,
  excelColumns = [],
  excelDateColumns = null
) {
  const dateColumns = excelDateColumns || (row && row._dateCols) || null;
  const matched = [];
  const unmatched = [];
  const columnByNormalizedKey = Object.create(null);

  const sourceColumns =
    excelColumns && excelColumns.length > 0
      ? excelColumns
      : row
        ? Object.keys(row).filter((columnKey) => !columnKey.startsWith("_"))
        : [];

  for (const columnName of sourceColumns) {
    const normalizedKey = normalizeMergeKey(columnName);
    if (normalizedKey && !(normalizedKey in columnByNormalizedKey)) {
      columnByNormalizedKey[normalizedKey] = columnName;
    }
  }

  for (const [normalizedAlias, targetColumn] of Object.entries(MERGE_KEY_ALIASES)) {
    const normalizedTarget = normalizeMergeKey(targetColumn);
    if (normalizedTarget in columnByNormalizedKey && !(normalizedAlias in columnByNormalizedKey)) {
      columnByNormalizedKey[normalizedAlias] = columnByNormalizedKey[normalizedTarget];
    }
  }

  for (const token of placeholders || []) {
    const normalizedKey = normalizeMergeKey(token);
    const columnName = normalizedKey ? columnByNormalizedKey[normalizedKey] : null;
    if (columnName) {
      matched.push({
        token,
        col: columnName,
        isExtra: !CORE_EDITOR_COLUMNS.has(columnName),
        isDate: isDateColumn(columnName, row ? row[columnName] : null, dateColumns),
      });
    } else {
      unmatched.push({ token });
    }
  }

  return { matched, unmatched };
}

function forEachHyperlinkRelationship(relsXmlString, visitor) {
  const xmlDocument = new DOMParser().parseFromString(relsXmlString, "application/xml");
  assertNoXmlParseError(xmlDocument);

  const relationshipElements = xmlDocument.getElementsByTagName("Relationship");
  for (let i = 0; i < relationshipElements.length; i++) {
    const relationshipElement = relationshipElements[i];
    const type = relationshipElement.getAttribute("Type") || "";
    if (!type.toLowerCase().includes("hyperlink")) continue;
    const normalizedTarget = (relationshipElement.getAttribute("Target") || "")
      .trim()
      .replace(/\/+$/, "")
      .toLowerCase();
    visitor(relationshipElement, normalizedTarget);
  }
  return xmlDocument;
}

function updateHyperlinksInRelsXml(relsXmlString, friendlyUrl, driveLink) {
  let changed = false;
  const xmlDocument = forEachHyperlinkRelationship(
    relsXmlString,
    (relationshipElement, normalizedTarget) => {
      if (normalizedTarget === HYPERLINK_PLACEHOLDER_TARGETS.friendlyUrl && friendlyUrl) {
        relationshipElement.setAttribute("Target", friendlyUrl);
        changed = true;
      } else if (normalizedTarget === HYPERLINK_PLACEHOLDER_TARGETS.driveLink && driveLink) {
        relationshipElement.setAttribute("Target", driveLink);
        changed = true;
      }
    }
  );
  return changed ? serializeXmlWithProlog(xmlDocument, relsXmlString) : relsXmlString;
}

function inspectRelsHyperlinkPlaceholders(relsXmlString) {
  let hasFriendlyUrlLink = false;
  let hasDriveFolderLink = false;
  forEachHyperlinkRelationship(relsXmlString, (_relationshipElement, normalizedTarget) => {
    if (normalizedTarget === HYPERLINK_PLACEHOLDER_TARGETS.friendlyUrl) {
      hasFriendlyUrlLink = true;
    } else if (normalizedTarget === HYPERLINK_PLACEHOLDER_TARGETS.driveLink) {
      hasDriveFolderLink = true;
    }
  });
  return { hasFriendlyUrlLink, hasDriveFolderLink };
}

async function prepareTemplateCache(templateBuffer) {
  const baseZip = await JSZip.loadAsync(templateBuffer);
  const xmlEntries = [];
  const relsEntries = [];
  const foundSet = new Set();
  const placeholders = [];
  const hyperlinkFlags = { hasFriendlyUrlLink: false, hasDriveFolderLink: false };

  for (const [path, entry] of Object.entries(baseZip.files)) {
    if (entry.dir) continue;
    if (DOCX_TEXT_XML_RE.test(path)) {
      const xml = await entry.async("string");
      xmlEntries.push({ path, xml });
      extractPlaceholdersFromXmlString(xml, foundSet, placeholders);
    } else if (DOCX_RELS_RE.test(path)) {
      const xml = await entry.async("string");
      relsEntries.push({ path, xml });
      const flags = inspectRelsHyperlinkPlaceholders(xml);
      if (flags.hasFriendlyUrlLink) hyperlinkFlags.hasFriendlyUrlLink = true;
      if (flags.hasDriveFolderLink) hyperlinkFlags.hasDriveFolderLink = true;
    }
  }

  return { baseZip, xmlEntries, relsEntries, placeholders, hyperlinkFlags };
}

async function getOrCreateTemplateCache(templateRecord) {
  if (!templateRecord) return null;
  if (!templateRecord.cachePromise) {
    templateRecord.cachePromise = prepareTemplateCache(templateRecord.buf)
      .then((cache) => {
        templateRecord.placeholders = cache.placeholders;
        templateRecord.hyperlinkFlags = cache.hyperlinkFlags;
        return cache;
      })
      .catch((err) => {
        templateRecord.cachePromise = null;
        throw err;
      });
  }
  return templateRecord.cachePromise;
}

function applyMergeToZip(zip, xmlEntries, relsEntries, mergeInfo) {
  for (const { path, xml } of xmlEntries) {
    zip.file(path, replaceTextInXmlString(xml, mergeInfo.textMap, mergeInfo.normalizedMap));
  }
  for (const { path, xml } of relsEntries) {
    zip.file(path, updateHyperlinksInRelsXml(xml, mergeInfo.friendlyUrl, mergeInfo.driveLink));
  }
}

async function generateMergedDocx(templateBuffer, mergeInfo, options = {}) {
  const { previewFast = false, cachedTemplate = null } = options;
  let zip;

  if (cachedTemplate && cachedTemplate.baseZip) {
    // Shallow-copy ZipObjects so JSZip preserves CompressedObject streams for untouched media/fonts
    zip = new JSZip();
    for (const [path, zipEntryObject] of Object.entries(cachedTemplate.baseZip.files)) {
      zip.files[path] = zipEntryObject;
    }
    applyMergeToZip(zip, cachedTemplate.xmlEntries, cachedTemplate.relsEntries, mergeInfo);
  } else {
    zip = await JSZip.loadAsync(templateBuffer);
    const xmlEntries = [];
    const relsEntries = [];
    for (const path of Object.keys(zip.files)) {
      if (DOCX_TEXT_XML_RE.test(path)) {
        xmlEntries.push({ path, xml: await zip.file(path).async("string") });
      } else if (DOCX_RELS_RE.test(path)) {
        relsEntries.push({ path, xml: await zip.file(path).async("string") });
      }
    }
    applyMergeToZip(zip, xmlEntries, relsEntries, mergeInfo);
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

function isSchoolEmailPdfHeaderStripTarget(templateOrFileName) {
  if (!templateOrFileName) return false;
  if (
    typeof templateOrFileName === "object" &&
    templateOrFileName.category &&
    templateOrFileName.category !== "school"
  ) {
    return false;
  }
  const fileName =
    typeof templateOrFileName === "string"
      ? templateOrFileName.trim()
      : String(templateOrFileName.name || "").trim();
  if (!fileName) return false;
  if (typeof templateOrFileName === "object" && templateOrFileName.category === "school") {
    return /^(?:SCHOOL\s*-\s*)?Email\s*[1-4]\b/i.test(fileName);
  }
  return /^SCHOOL\s*-\s*Email\s*[1-4]\b/i.test(fileName);
}

function paragraphHasProtectedContent(paragraphElement) {
  return (
    paragraphElement.getElementsByTagNameNS("*", "sectPr").length > 0 ||
    paragraphElement.getElementsByTagNameNS("*", "drawing").length > 0 ||
    paragraphElement.getElementsByTagNameNS("*", "pict").length > 0
  );
}

function stripSchoolEmailHeaderBlockFromXml(xmlString) {
  const xmlDocument = new DOMParser().parseFromString(xmlString, "application/xml");
  assertNoXmlParseError(xmlDocument);

  const body = xmlDocument.getElementsByTagNameNS(WORD_XML_NAMESPACE, "body")[0];
  if (!body) return xmlString;

  const leadingParagraphs = [];
  for (let child = body.firstChild; child && leadingParagraphs.length < 12; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    if (child.namespaceURI === WORD_XML_NAMESPACE && child.localName === "p") {
      leadingParagraphs.push(child);
    } else {
      break;
    }
  }
  if (leadingParagraphs.length === 0) return xmlString;

  const getTrimmed = (paragraphElement) =>
    String(paragraphElement.textContent || "").replace(/\s+/g, " ").trim();
  const startIndex = leadingParagraphs.findIndex(
    (paragraphElement) => getTrimmed(paragraphElement) !== ""
  );
  if (
    startIndex === -1 ||
    !/^Email\s*#\s*[1-4]\s*:/i.test(getTrimmed(leadingParagraphs[startIndex]))
  ) {
    return xmlString;
  }

  let firstDividerIndex = -1;
  for (let i = startIndex + 1; i < leadingParagraphs.length; i++) {
    if (isDividerLine(getTrimmed(leadingParagraphs[i]))) {
      firstDividerIndex = i;
      break;
    }
  }
  if (firstDividerIndex === -1) return xmlString;

  let secondDividerIndex = -1;
  for (let i = firstDividerIndex + 1; i < leadingParagraphs.length; i++) {
    if (isDividerLine(getTrimmed(leadingParagraphs[i]))) {
      secondDividerIndex = i;
      break;
    }
  }
  if (secondDividerIndex === -1) return xmlString;

  let hasSubject = false;
  for (let i = firstDividerIndex + 1; i < secondDividerIndex; i++) {
    if (/^Subject\s*:/i.test(getTrimmed(leadingParagraphs[i]))) {
      hasSubject = true;
      break;
    }
  }
  if (!hasSubject) return xmlString;

  for (let i = 0; i <= secondDividerIndex; i++) {
    if (paragraphHasProtectedContent(leadingParagraphs[i])) {
      return xmlString;
    }
  }

  let removeThroughIndex = secondDividerIndex;
  while (
    removeThroughIndex + 1 < leadingParagraphs.length &&
    getTrimmed(leadingParagraphs[removeThroughIndex + 1]) === "" &&
    !paragraphHasProtectedContent(leadingParagraphs[removeThroughIndex + 1])
  ) {
    removeThroughIndex++;
  }

  for (let i = 0; i <= removeThroughIndex; i++) {
    body.removeChild(leadingParagraphs[i]);
  }

  return serializeXmlWithProlog(xmlDocument, xmlString);
}

async function stripSchoolEmailHeaderBlockFromDocx(docxBytes) {
  const zip = await JSZip.loadAsync(docxBytes);
  const documentXmlPath = Object.keys(zip.files).find(
    (archivePath) => archivePath.toLowerCase() === "word/document.xml"
  );
  if (!documentXmlPath) return docxBytes;

  const originalXml = await zip.file(documentXmlPath).async("string");
  const strippedXml = stripSchoolEmailHeaderBlockFromXml(originalXml);
  if (strippedXml === originalXml) return docxBytes;

  zip.file(documentXmlPath, strippedXml);
  return zip.generateAsync({
    type: "uint8array",
    compression: "STORE",
  });
}
