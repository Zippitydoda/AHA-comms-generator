/* KHC Communication Merge Studio — OpenXML (.docx) Merge Engine */

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_NS = "http://www.w3.org/XML/1998/namespace";
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const DOCX_TEXT_XML_RE = /^word\/(document|header\d*|footer\d*)\.xml$/i;
const DOCX_RELS_RE = /^word\/_rels\/.*\.rels$/i;
const MERGE_TOKEN_RE = /\{\{[^{}]+\}\}/g;
const HYPERLINK_PLACEHOLDER_TARGETS = {
  friendlyUrl: "https://replace-me",
  driveLink: "https://replace-google-folder",
};

function getXmlAttr(el, ns, prefix, localName) {
  return el.getAttributeNS(ns, localName) || el.getAttribute(`${prefix}:${localName}`) || "";
}

function getWAttr(el, localName) {
  return getXmlAttr(el, W_NS, "w", localName);
}

function isDividerLine(text) {
  return /^[-—–_]{3,}$/.test(String(text || "").trim());
}

function assertNoXmlParseError(xmlDoc) {
  if (xmlDoc && typeof xmlDoc.getElementsByTagName === "function") {
    const errors = xmlDoc.getElementsByTagName("parsererror");
    if (errors && errors.length > 0) {
      throw new Error("Invalid OpenXML content in Word template.");
    }
  }
}

function sanitizeSymbolElements(xmlDoc) {
  const syms = xmlDoc.getElementsByTagNameNS(W_NS, "sym");
  for (let i = 0; i < syms.length; i++) {
    const sym = syms[i];
    const ch =
      sym.getAttributeNS(W_NS, "char") ??
      sym.getAttribute("w:char") ??
      sym.getAttribute("char");
    if (ch !== null && !/^[0-9a-fA-F]{1,6}$/.test(String(ch).trim())) {
      if (typeof sym.removeAttributeNS === "function") {
        sym.removeAttributeNS(W_NS, "char");
      }
      if (typeof sym.removeAttribute === "function") {
        sym.removeAttribute("w:char");
        sym.removeAttribute("char");
      } else {
        sym.setAttribute("w:char", "");
      }
    }
  }
}

function serializeXmlWithProlog(xmlDoc, originalXml) {
  const prologMatch = originalXml.match(/^<\?xml[^?]*\?>\s*/);
  const serialized = new XMLSerializer().serializeToString(xmlDoc);
  if (prologMatch && !serialized.startsWith("<?xml")) {
    return prologMatch[0] + serialized;
  }
  return serialized;
}

function getRunText(runEl) {
  let out = "";
  for (let child = runEl.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    const local = child.localName;
    if (local === "t") {
      out += child.textContent || "";
    } else if (local === "br" || local === "cr") {
      const typeAttr = getWAttr(child, "type");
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
  // only remove text, tab, and textWrapping break children, remembering where text belonged.
  const toRemove = [];
  let anchorNode = null;
  let seenTextChild = false;

  for (let child = runEl.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    const local = child.localName;
    const brType = local === "br" ? getWAttr(child, "type") : "";
    const isRemovableTextNode =
      local === "t" ||
      local === "cr" ||
      local === "tab" ||
      (local === "br" && (!brType || brType === "textWrapping"));

    if (isRemovableTextNode) {
      seenTextChild = true;
      toRemove.push(child);
    } else if (seenTextChild && !anchorNode && local !== "rPr") {
      anchorNode = child;
    }
  }
  for (const node of toRemove) {
    runEl.removeChild(node);
  }

  if (!newText) return;

  const insertRunChild = (node) => {
    if (anchorNode && typeof runEl.insertBefore === "function") {
      runEl.insertBefore(node, anchorNode);
    } else {
      runEl.appendChild(node);
    }
  };

  const lines = newText.split("\n");
  for (let lineIdx = 0; lineIdx < lines.length; lineIdx++) {
    if (lineIdx > 0) {
      insertRunChild(xmlDoc.createElementNS(W_NS, "w:br"));
    }
    const tabParts = lines[lineIdx].split("\t");
    for (let tabIdx = 0; tabIdx < tabParts.length; tabIdx++) {
      if (tabIdx > 0) {
        insertRunChild(xmlDoc.createElementNS(W_NS, "w:tab"));
      }
      const seg = tabParts[tabIdx];
      if (seg.length > 0) {
        const tEl = xmlDoc.createElementNS(W_NS, "w:t");
        if (/^\s|\s$/.test(seg) || seg.includes("  ")) {
          tEl.setAttributeNS(XML_NS, "xml:space", "preserve");
        }
        tEl.textContent = seg;
        insertRunChild(tEl);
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

function forEachParagraphRunGroup(xmlDoc, callback) {
  const paragraphs = xmlDoc.getElementsByTagNameNS(W_NS, "p");
  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];
    callback(getDirectChildRuns(p));

    // Inspect runs inside <w:hyperlink>, <w:sdtContent>, <w:smartTag>, <w:ins>
    for (let child = p.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1 || child.namespaceURI !== W_NS) continue;
      if (
        child.localName === "hyperlink" ||
        child.localName === "smartTag" ||
        child.localName === "ins"
      ) {
        callback(getDirectChildRuns(child));
      } else if (child.localName === "sdt") {
        const sdtContents = child.getElementsByTagNameNS(W_NS, "sdtContent");
        for (let s = 0; s < sdtContents.length; s++) {
          callback(getDirectChildRuns(sdtContents[s]));
        }
      }
    }
  }
}

function findRunSpanForRange(runTexts, matchStart, matchEnd) {
  let pos = 0;
  let firstIdx = null;
  let lastIdx = null;
  let firstOffset = 0;
  let lastOffset = 0;

  for (let i = 0; i < runTexts.length; i++) {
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

  if (firstIdx === null || lastIdx === null) return null;
  return { firstIdx, lastIdx, firstOffset, lastOffset };
}

function spliceRunsWithReplacement(xmlDoc, runs, runTexts, span, replacementValue) {
  const { firstIdx, lastIdx, firstOffset, lastOffset } = span;
  if (firstIdx === lastIdx) {
    const text = runTexts[firstIdx];
    setRunText(
      xmlDoc,
      runs[firstIdx],
      text.slice(0, firstOffset) + replacementValue + text.slice(lastOffset)
    );
    return;
  }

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

function replaceInRuns(xmlDoc, runs, replacements, normalizedMap = null) {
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
    const norm = normalizeMergeKey(rawToken);
    const entry = norm ? lookup[norm] : null;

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

    spliceRunsWithReplacement(xmlDoc, runs, runTexts, span, replacementValue);
    searchFrom = matchStart + replacementValue.length;
    runTexts = runs.map(getRunText);
    fullText = runTexts.join("");
  }
}

function replaceTextInXmlString(xmlString, textMap, normalizedMap = null) {
  const xmlDoc = new DOMParser().parseFromString(xmlString, "application/xml");
  assertNoXmlParseError(xmlDoc);
  sanitizeSymbolElements(xmlDoc);
  const lookup = normalizedMap || buildNormalizedLookupFromMap(textMap);

  forEachParagraphRunGroup(xmlDoc, (runs) => {
    replaceInRuns(xmlDoc, runs, textMap, lookup);
  });

  return serializeXmlWithProlog(xmlDoc, xmlString);
}

function extractPlaceholdersFromXmlString(xmlString, foundSet, foundList) {
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlString, "application/xml");
  assertNoXmlParseError(xmlDoc);

  forEachParagraphRunGroup(xmlDoc, (runs) => {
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
  const xmlTargets = Object.keys(zip.files).filter((p) => DOCX_TEXT_XML_RE.test(p));
  const foundSet = new Set();
  const foundList = [];
  for (const xmlPath of xmlTargets) {
    const xmlStr = await zip.file(xmlPath).async("string");
    extractPlaceholdersFromXmlString(xmlStr, foundSet, foundList);
  }
  return foundList;
}

function analyzeTemplateMergeFields(
  placeholders,
  row = null,
  excelColumns = [],
  excelDateColumns = null
) {
  const dateCols = excelDateColumns || (row && row._dateCols) || null;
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
        isDate: isDateColumn(col, row ? row[col] : null, dateCols),
      });
    } else {
      unmatched.push({ token });
    }
  }

  return { matched, unmatched };
}

function forEachHyperlinkRelationship(relsXmlString, visitor) {
  const xmlDoc = new DOMParser().parseFromString(relsXmlString, "application/xml");
  assertNoXmlParseError(xmlDoc);

  const rels = xmlDoc.getElementsByTagName("Relationship");
  for (let i = 0; i < rels.length; i++) {
    const rel = rels[i];
    const type = rel.getAttribute("Type") || "";
    if (!type.toLowerCase().includes("hyperlink")) continue;
    const normalizedTarget = (rel.getAttribute("Target") || "")
      .trim()
      .replace(/\/+$/, "")
      .toLowerCase();
    visitor(rel, normalizedTarget);
  }
  return xmlDoc;
}

function updateHyperlinksInRelsXml(relsXmlString, friendlyUrl, driveLink) {
  let changed = false;
  const xmlDoc = forEachHyperlinkRelationship(relsXmlString, (rel, normalized) => {
    if (normalized === HYPERLINK_PLACEHOLDER_TARGETS.friendlyUrl && friendlyUrl) {
      rel.setAttribute("Target", friendlyUrl);
      changed = true;
    } else if (normalized === HYPERLINK_PLACEHOLDER_TARGETS.driveLink && driveLink) {
      rel.setAttribute("Target", driveLink);
      changed = true;
    }
  });
  return changed ? serializeXmlWithProlog(xmlDoc, relsXmlString) : relsXmlString;
}

function inspectRelsHyperlinkPlaceholders(relsXmlString) {
  let hasFriendlyUrlLink = false;
  let hasDriveFolderLink = false;
  forEachHyperlinkRelationship(relsXmlString, (_rel, normalized) => {
    if (normalized === HYPERLINK_PLACEHOLDER_TARGETS.friendlyUrl) {
      hasFriendlyUrlLink = true;
    } else if (normalized === HYPERLINK_PLACEHOLDER_TARGETS.driveLink) {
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

async function getOrCreateTemplateCache(tmpl) {
  if (!tmpl) return null;
  if (!tmpl.cachePromise) {
    tmpl.cachePromise = prepareTemplateCache(tmpl.buf)
      .then((cache) => {
        tmpl.placeholders = cache.placeholders;
        tmpl.hyperlinkFlags = cache.hyperlinkFlags;
        return cache;
      })
      .catch((err) => {
        tmpl.cachePromise = null;
        throw err;
      });
  }
  return tmpl.cachePromise;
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
    for (const [path, zipObj] of Object.entries(cachedTemplate.baseZip.files)) {
      zip.files[path] = zipObj;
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

function isSchoolEmailPdfHeaderStripTarget(tmplOrName) {
  if (!tmplOrName) return false;
  if (typeof tmplOrName === "object" && tmplOrName.category && tmplOrName.category !== "school") {
    return false;
  }
  const fileName =
    typeof tmplOrName === "string" ? tmplOrName.trim() : String(tmplOrName.name || "").trim();
  if (!fileName) return false;
  if (typeof tmplOrName === "object" && tmplOrName.category === "school") {
    return /^(?:SCHOOL\s*-\s*)?Email\s*[1-4]\b/i.test(fileName);
  }
  return /^SCHOOL\s*-\s*Email\s*[1-4]\b/i.test(fileName);
}

function paragraphHasProtectedContent(pEl) {
  return (
    pEl.getElementsByTagNameNS("*", "sectPr").length > 0 ||
    pEl.getElementsByTagNameNS("*", "drawing").length > 0 ||
    pEl.getElementsByTagNameNS("*", "pict").length > 0
  );
}

function stripSchoolEmailHeaderBlockFromXml(xmlString) {
  const xmlDoc = new DOMParser().parseFromString(xmlString, "application/xml");
  assertNoXmlParseError(xmlDoc);

  const body = xmlDoc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) return xmlString;

  const leadingParagraphs = [];
  for (let child = body.firstChild; child && leadingParagraphs.length < 12; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    if (child.namespaceURI === W_NS && child.localName === "p") {
      leadingParagraphs.push(child);
    } else {
      break;
    }
  }
  if (leadingParagraphs.length === 0) return xmlString;

  const getTrimmed = (pEl) => String(pEl.textContent || "").replace(/\s+/g, " ").trim();
  const startIdx = leadingParagraphs.findIndex((pEl) => getTrimmed(pEl) !== "");
  if (startIdx === -1 || !/^Email\s*#\s*[1-4]\s*:/i.test(getTrimmed(leadingParagraphs[startIdx]))) {
    return xmlString;
  }

  let firstDividerIdx = -1;
  for (let i = startIdx + 1; i < leadingParagraphs.length; i++) {
    if (isDividerLine(getTrimmed(leadingParagraphs[i]))) {
      firstDividerIdx = i;
      break;
    }
  }
  if (firstDividerIdx === -1) return xmlString;

  let secondDividerIdx = -1;
  for (let i = firstDividerIdx + 1; i < leadingParagraphs.length; i++) {
    if (isDividerLine(getTrimmed(leadingParagraphs[i]))) {
      secondDividerIdx = i;
      break;
    }
  }
  if (secondDividerIdx === -1) return xmlString;

  let hasSubject = false;
  for (let i = firstDividerIdx + 1; i < secondDividerIdx; i++) {
    if (/^Subject\s*:/i.test(getTrimmed(leadingParagraphs[i]))) {
      hasSubject = true;
      break;
    }
  }
  if (!hasSubject) return xmlString;

  for (let i = 0; i <= secondDividerIdx; i++) {
    if (paragraphHasProtectedContent(leadingParagraphs[i])) {
      return xmlString;
    }
  }

  let removeThroughIdx = secondDividerIdx;
  while (
    removeThroughIdx + 1 < leadingParagraphs.length &&
    getTrimmed(leadingParagraphs[removeThroughIdx + 1]) === "" &&
    !paragraphHasProtectedContent(leadingParagraphs[removeThroughIdx + 1])
  ) {
    removeThroughIdx++;
  }

  for (let i = 0; i <= removeThroughIdx; i++) {
    body.removeChild(leadingParagraphs[i]);
  }

  return serializeXmlWithProlog(xmlDoc, xmlString);
}

async function stripSchoolEmailHeaderBlockFromDocx(docxBytes) {
  const zip = await JSZip.loadAsync(docxBytes);
  const docPath = Object.keys(zip.files).find((p) => p.toLowerCase() === "word/document.xml");
  if (!docPath) return docxBytes;

  const originalXml = await zip.file(docPath).async("string");
  const strippedXml = stripSchoolEmailHeaderBlockFromXml(originalXml);
  if (strippedXml === originalXml) return docxBytes;

  zip.file(docPath, strippedXml);
  return zip.generateAsync({
    type: "uint8array",
    compression: "STORE",
  });
}
