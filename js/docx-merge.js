/* KHC Communication Merge Studio — OpenXML (.docx) Merge Engine */

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_NS = "http://www.w3.org/XML/1998/namespace";
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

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

function replaceInRuns(xmlDoc, runs, replacements, normalizedMap = null) {
  if (!runs || runs.length === 0) return;

  const lookup = normalizedMap || buildNormalizedLookupFromMap(replacements);
  if (!lookup || Object.keys(lookup).length === 0) return;

  let searchFrom = 0;
  let runTexts = runs.map(getRunText);
  let fullText = runTexts.join("");

  while (true) {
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
    runTexts = runs.map(getRunText);
    fullText = runTexts.join("");
  }
}

function replaceTextInXmlString(xmlString, textMap, normalizedMap = null) {
  const prologMatch = xmlString.match(/^<\?xml[^?]*\?>\s*/);
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlString, "application/xml");
  const lookup = normalizedMap || buildNormalizedLookupFromMap(textMap);

  forEachParagraphRunGroup(xmlDoc, (runs) => {
    replaceInRuns(xmlDoc, runs, textMap, lookup);
  });

  let serialized = new XMLSerializer().serializeToString(xmlDoc);
  if (prologMatch && !serialized.startsWith("<?xml")) {
    serialized = prologMatch[0] + serialized;
  }
  return serialized;
}

function extractPlaceholdersFromXmlString(xmlString, foundSet, foundList) {
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlString, "application/xml");

  forEachParagraphRunGroup(xmlDoc, (runs) => {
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
  });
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

function analyzeTemplateMergeFields(
  placeholders,
  row = null,
  excelColumns = typeof state !== "undefined" ? state.excelColumns : []
) {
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

async function prepareTemplateCache(templateBuffer) {
  const zip = await JSZip.loadAsync(templateBuffer);
  const xmlEntries = [];
  const relsEntries = [];
  const staticEntries = [];

  for (const [path, entry] of Object.entries(zip.files)) {
    if (entry.dir) {
      staticEntries.push({ path, dir: true });
      continue;
    }
    if (/^word\/(document|header\d*|footer\d*)\.xml$/i.test(path)) {
      xmlEntries.push({ path, xml: await entry.async("string") });
    } else if (/^word\/_rels\/.*\.rels$/i.test(path)) {
      relsEntries.push({ path, xml: await entry.async("string") });
    } else {
      staticEntries.push({ path, dir: false, data: await entry.async("uint8array") });
    }
  }

  return { xmlEntries, relsEntries, staticEntries };
}

async function generateMergedDocx(templateBuffer, mergeInfo, options = {}) {
  const { previewFast = false, cachedTemplate = null } = options;
  let zip;

  if (cachedTemplate) {
    zip = new JSZip();
    for (const item of cachedTemplate.staticEntries) {
      if (item.dir) {
        zip.folder(item.path);
      } else {
        zip.file(item.path, item.data);
      }
    }
    for (const { path, xml } of cachedTemplate.xmlEntries) {
      const updatedXml = replaceTextInXmlString(
        xml,
        mergeInfo.textMap,
        mergeInfo.normalizedMap
      );
      zip.file(path, updatedXml);
    }
    for (const { path, xml } of cachedTemplate.relsEntries) {
      const updatedRels = updateHyperlinksInRelsXml(
        xml,
        mergeInfo.friendlyUrl,
        mergeInfo.driveLink
      );
      zip.file(path, updatedRels);
    }
  } else {
    zip = await JSZip.loadAsync(templateBuffer);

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
