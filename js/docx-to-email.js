/* KHC Communication Merge Studio — Pure-JS Merged .docx → Outlook HTML + Inline Images + .eml */

const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const V_NS = "urn:schemas-microsoft-com:vml";

const MIME_BY_EXT = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  webp: "image/webp",
  svg: "image/svg+xml",
};

const BASE64_CHARS = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

function uint8ArrayToBase64(bytes) {
  if (!bytes || bytes.length === 0) return "";
  const len = bytes.length;
  const parts = [];
  for (let i = 0; i < len; i += 3) {
    const b0 = bytes[i];
    const hasB1 = i + 1 < len;
    const hasB2 = i + 2 < len;
    const b1 = hasB1 ? bytes[i + 1] : 0;
    const b2 = hasB2 ? bytes[i + 2] : 0;
    const triplet = (b0 << 16) | (b1 << 8) | b2;
    parts.push(
      BASE64_CHARS[(triplet >> 18) & 63],
      BASE64_CHARS[(triplet >> 12) & 63],
      hasB1 ? BASE64_CHARS[(triplet >> 6) & 63] : "=",
      hasB2 ? BASE64_CHARS[triplet & 63] : "="
    );
  }
  return parts.join("");
}

function utf8StringToBytes(str) {
  const utf8 = unescape(encodeURIComponent(String(str || "")));
  const bytes = new Uint8Array(utf8.length);
  for (let i = 0; i < utf8.length; i++) {
    bytes[i] = utf8.charCodeAt(i);
  }
  return bytes;
}

function wrapBase64Lines(b64, lineLen = 76) {
  if (!b64) return "";
  const chunks = [];
  for (let i = 0; i < b64.length; i += lineLen) {
    chunks.push(b64.slice(i, i + lineLen));
  }
  return chunks.join("\r\n");
}

function resolveWordMediaZipPath(target) {
  let clean = String(target || "").replace(/\\/g, "/").trim();
  if (!clean) return "";
  if (clean.startsWith("/")) {
    clean = clean.replace(/^\/+/, "");
  } else {
    clean = clean.replace(/^\.\//, "");
    if (!/^word\//i.test(clean)) {
      clean = `word/${clean}`;
    }
  }
  return clean;
}

function getMimeTypeForFilename(filePath) {
  const extMatch = String(filePath || "").toLowerCase().match(/\.([a-z0-9]+)$/);
  const ext = extMatch ? extMatch[1] : "";
  return MIME_BY_EXT[ext] || "application/octet-stream";
}

function isDividerLine(text) {
  const t = String(text || "").trim();
  return /^[-—–_]{3,}$/.test(t);
}

function isGreetingLine(text) {
  return /^(?:hello|hi|dear|good\s+(?:morning|afternoon|evening))\b/i.test(String(text || "").trim());
}

function buildFallbackEmailSubject(schoolName, templateName) {
  const cleanSchool = cleanStr(schoolName);
  let title = String(templateName || "Kids Heart Challenge Communication")
    .replace(/\.docx$/i, "")
    .replace(/^(?:\d+\s+)?TEMPLATE\s*-\s*/i, "")
    .replace(/^SCHOOL\s*-\s*/i, "")
    .replace(/\s*-\s*(?:Mth00|Mon00|[A-Z][a-z]{2}\d{2})$/i, "")
    .trim();
  title = title || "Kids Heart Challenge";
  return cleanSchool ? `${cleanSchool} — ${title}` : title;
}

function parseDocumentRelsMap(relsXmlString) {
  const map = new Map();
  if (!relsXmlString) return map;
  const doc = new DOMParser().parseFromString(relsXmlString, "application/xml");
  assertNoXmlParseError(doc);
  const rels = doc.getElementsByTagName("Relationship");
  for (let i = 0; i < rels.length; i++) {
    const rel = rels[i];
    const id = rel.getAttribute("Id");
    if (!id) continue;
    map.set(id, {
      id,
      type: rel.getAttribute("Type") || "",
      target: rel.getAttribute("Target") || "",
      targetMode: rel.getAttribute("TargetMode") || "",
    });
  }
  return map;
}

function parseNumberingFormats(numberingXmlString) {
  const map = new Map(); // `${numId}:${ilvl}` -> "ul" | "ol"
  if (!numberingXmlString) return map;
  const doc = new DOMParser().parseFromString(numberingXmlString, "application/xml");
  assertNoXmlParseError(doc);

  const abstractFormats = new Map();
  const absNodes = doc.getElementsByTagNameNS(W_NS, "abstractNum");
  for (let i = 0; i < absNodes.length; i++) {
    const abs = absNodes[i];
    const absId = abs.getAttributeNS(W_NS, "abstractNumId") || abs.getAttribute("w:abstractNumId");
    if (!absId) continue;
    const lvls = abs.getElementsByTagNameNS(W_NS, "lvl");
    for (let j = 0; j < lvls.length; j++) {
      const lvl = lvls[j];
      const ilvl = lvl.getAttributeNS(W_NS, "ilvl") || lvl.getAttribute("w:ilvl") || "0";
      const fmtEl = lvl.getElementsByTagNameNS(W_NS, "numFmt")[0];
      const val = fmtEl ? fmtEl.getAttributeNS(W_NS, "val") || fmtEl.getAttribute("w:val") || "" : "";
      abstractFormats.set(`${absId}:${ilvl}`, val.toLowerCase() === "bullet" ? "ul" : "ol");
    }
  }

  const numNodes = doc.getElementsByTagNameNS(W_NS, "num");
  for (let i = 0; i < numNodes.length; i++) {
    const num = numNodes[i];
    const numId = num.getAttributeNS(W_NS, "numId") || num.getAttribute("w:numId");
    if (!numId) continue;
    const refEl = num.getElementsByTagNameNS(W_NS, "abstractNumId")[0];
    const absId = refEl ? refEl.getAttributeNS(W_NS, "val") || refEl.getAttribute("w:val") : "";
    if (!absId) continue;
    for (let ilvl = 0; ilvl <= 8; ilvl++) {
      const key = `${absId}:${ilvl}`;
      if (abstractFormats.has(key)) {
        map.set(`${numId}:${ilvl}`, abstractFormats.get(key));
      }
    }
  }

  return map;
}

function getParagraphRawText(pEl) {
  let out = "";
  for (let child = pEl.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1 || child.namespaceURI !== W_NS) continue;
    if (child.localName === "r") {
      out += getRunText(child);
    } else if (
      child.localName === "hyperlink" ||
      child.localName === "smartTag" ||
      child.localName === "ins"
    ) {
      for (const r of getDirectChildRuns(child)) {
        out += getRunText(r);
      }
    } else if (child.localName === "sdt") {
      const contents = child.getElementsByTagNameNS(W_NS, "sdtContent");
      for (let s = 0; s < contents.length; s++) {
        for (const r of getDirectChildRuns(contents[s])) {
          out += getRunText(r);
        }
      }
    }
  }
  return out.replace(/\s+/g, " ").trim();
}

function extractBodyBlocks(bodyEl) {
  const blocks = [];
  if (!bodyEl) return blocks;

  function visitContainer(containerEl) {
    for (let child = containerEl.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1 || child.namespaceURI !== W_NS) continue;
      if (child.localName === "p") {
        const text = getParagraphRawText(child);
        const hasBlip =
          child.getElementsByTagNameNS(A_NS, "blip").length > 0 ||
          child.getElementsByTagNameNS(V_NS, "imagedata").length > 0;
        blocks.push({ type: "p", el: child, text, hasBlip });
      } else if (child.localName === "tbl") {
        const text = (child.textContent || "").replace(/\s+/g, " ").trim();
        const hasBlip =
          child.getElementsByTagNameNS(A_NS, "blip").length > 0 ||
          child.getElementsByTagNameNS(V_NS, "imagedata").length > 0;
        blocks.push({ type: "tbl", el: child, text, hasBlip });
      } else if (child.localName === "sdt") {
        const contents = child.getElementsByTagNameNS(W_NS, "sdtContent");
        for (let i = 0; i < contents.length; i++) {
          visitContainer(contents[i]);
        }
      }
    }
  }

  visitContainer(bodyEl);
  return blocks;
}

function extractSubjectAndBodyBlocks(blocks, context = {}) {
  let firstIdx = 0;
  while (firstIdx < blocks.length && !blocks[firstIdx].text && !blocks[firstIdx].hasBlip) {
    firstIdx++;
  }
  if (firstIdx >= blocks.length) {
    return {
      subject: buildFallbackEmailSubject(context.schoolName, context.templateName),
      bodyBlocks: [],
    };
  }

  const firstBlock = blocks[firstIdx];

  // Helper to resolve `Subject: ...` or `Subject:` + next paragraph
  const readSubjectAt = (idx) => {
    const m = blocks[idx].text.match(/^subject\s*:\s*(.*)$/i);
    if (!m) return null;
    const inline = m[1].trim();
    if (inline) {
      return { subject: inline, afterSubjectIdx: idx + 1 };
    }
    let nextIdx = idx + 1;
    while (nextIdx < blocks.length && !blocks[nextIdx].text && !blocks[nextIdx].hasBlip) {
      nextIdx++;
    }
    if (
      nextIdx < blocks.length &&
      blocks[nextIdx].type === "p" &&
      blocks[nextIdx].text &&
      !isDividerLine(blocks[nextIdx].text)
    ) {
      return { subject: blocks[nextIdx].text.trim(), afterSubjectIdx: nextIdx + 1 };
    }
    return { subject: "", afterSubjectIdx: idx + 1 };
  };

  // Pattern 1: Leading `Subject:` line
  if (firstBlock.type === "p") {
    const leadingSubj = readSubjectAt(firstIdx);
    if (leadingSubj && leadingSubj.subject) {
      let bodyStart = leadingSubj.afterSubjectIdx;
      while (bodyStart < blocks.length && !blocks[bodyStart].text && !blocks[bodyStart].hasBlip) {
        bodyStart++;
      }
      if (bodyStart < blocks.length && isDividerLine(blocks[bodyStart].text)) {
        bodyStart++;
      }
      return { subject: leadingSubj.subject, bodyBlocks: blocks.slice(bodyStart) };
    }
  }

  // Pattern 2: School Package header block (`Email #1...` / `---` / `Subject: ...` / `---` before greeting)
  const scanLimit = Math.min(blocks.length, firstIdx + 7);
  let sawTopDivider = false;
  let subjectIdx = -1;
  for (let i = firstIdx; i < scanLimit; i++) {
    const b = blocks[i];
    if (b.type !== "p") break;
    if (isGreetingLine(b.text)) break;
    if (isDividerLine(b.text)) {
      sawTopDivider = true;
      continue;
    }
    if (sawTopDivider && /^subject\s*:/i.test(b.text)) {
      subjectIdx = i;
      break;
    }
  }
  if (subjectIdx !== -1) {
    const pkgSubj = readSubjectAt(subjectIdx);
    if (pkgSubj && pkgSubj.subject) {
      let bodyStart = pkgSubj.afterSubjectIdx;
      while (bodyStart < blocks.length && !blocks[bodyStart].text && !blocks[bodyStart].hasBlip) {
        bodyStart++;
      }
      if (bodyStart < blocks.length && isDividerLine(blocks[bodyStart].text)) {
        bodyStart++;
      }
      return { subject: pkgSubj.subject, bodyBlocks: blocks.slice(bodyStart) };
    }
  }

  // Pattern 3: Secretary Email top title line directly before a greeting (or obvious title heading)
  if (
    firstBlock.type === "p" &&
    !firstBlock.hasBlip &&
    firstBlock.text.length <= 120 &&
    !isGreetingLine(firstBlock.text)
  ) {
    let nextIdx = firstIdx + 1;
    while (nextIdx < blocks.length && !blocks[nextIdx].text && !blocks[nextIdx].hasBlip) {
      nextIdx++;
    }
    const nextIsGreeting = nextIdx < blocks.length && isGreetingLine(blocks[nextIdx].text);
    const looksLikeTitleHeading =
      /^[A-Z0-9\s#&'—–-]+$/.test(firstBlock.text) ||
      /\b(?:khc\s*email\s*#?\d+|staff\s*email|kickoff\s*reminder|social\s*media|communication\s*plan)\b/i.test(
        firstBlock.text
      );
    if (nextIsGreeting || looksLikeTitleHeading) {
      return {
        subject: firstBlock.text.trim(),
        bodyBlocks: blocks.slice(firstIdx + 1),
      };
    }
  }

  // Pattern 4: Body starts directly with greeting (or general text)
  return {
    subject: buildFallbackEmailSubject(context.schoolName, context.templateName),
    bodyBlocks: blocks.slice(firstIdx),
  };
}

function getRunInlineStyles(runEl) {
  let rPr = null;
  for (let child = runEl.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === 1 && child.namespaceURI === W_NS && child.localName === "rPr") {
      rPr = child;
      break;
    }
  }
  if (!rPr) return { css: "", hasUnderline: false };

  const styles = [];
  let hasUnderline = false;
  for (let child = rPr.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1 || child.namespaceURI !== W_NS) continue;
    const val = child.getAttributeNS(W_NS, "val") || child.getAttribute("w:val") || "";
    const isOff = val === "0" || val === "false" || val === "none";

    if (child.localName === "b" && !isOff) {
      styles.push("font-weight:700");
    } else if (child.localName === "i" && !isOff) {
      styles.push("font-style:italic");
    } else if (child.localName === "u" && !isOff) {
      styles.push("text-decoration:underline");
      hasUnderline = true;
    } else if (child.localName === "color" && /^[0-9a-fA-F]{6}$/.test(val)) {
      const upper = val.toUpperCase();
      if (upper !== "000000" && upper !== "AUTO") {
        styles.push(`color:#${upper}`);
      }
    } else if (child.localName === "sz" && /^\d+$/.test(val)) {
      const halfPts = Number(val);
      if (halfPts < 20 || halfPts > 26) {
        const pt = (halfPts / 2).toFixed(1).replace(/\.0$/, "");
        styles.push(`font-size:${pt}pt`);
      }
    }
  }

  return { css: styles.join(";"), hasUnderline };
}

function getParagraphListInfo(pEl, numberingMap) {
  const numPr = pEl.getElementsByTagNameNS(W_NS, "numPr")[0];
  if (!numPr) return null;
  const numIdEl = numPr.getElementsByTagNameNS(W_NS, "numId")[0];
  const ilvlEl = numPr.getElementsByTagNameNS(W_NS, "ilvl")[0];
  const numId = numIdEl ? numIdEl.getAttributeNS(W_NS, "val") || numIdEl.getAttribute("w:val") : "";
  const ilvl = ilvlEl ? ilvlEl.getAttributeNS(W_NS, "val") || ilvlEl.getAttribute("w:val") || "0" : "0";
  if (!numId || numId === "0") return null;
  const tag = numberingMap.get(`${numId}:${ilvl}`) || numberingMap.get(`${numId}:0`) || "ul";
  return { tag, numId, ilvl };
}

function getParagraphAlignment(pEl) {
  const pPr = pEl.getElementsByTagNameNS(W_NS, "pPr")[0];
  if (!pPr) return "";
  const jc = pPr.getElementsByTagNameNS(W_NS, "jc")[0];
  const val = jc ? (jc.getAttributeNS(W_NS, "val") || jc.getAttribute("w:val") || "").toLowerCase() : "";
  if (val === "center" || val === "right") return val;
  return "";
}

async function convertMergedDocxToEmail(docxBytes, context = {}) {
  const zip = await JSZip.loadAsync(docxBytes);
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("Merged .docx is missing word/document.xml.");
  }

  const docXml = await docFile.async("string");
  const xmlDoc = new DOMParser().parseFromString(docXml, "application/xml");
  assertNoXmlParseError(xmlDoc);

  const relsFile = zip.file("word/_rels/document.xml.rels");
  const relsMap = relsFile ? parseDocumentRelsMap(await relsFile.async("string")) : new Map();

  const numFile = zip.file("word/numbering.xml");
  const numberingMap = numFile ? parseNumberingFormats(await numFile.async("string")) : new Map();

  const bodyEl = xmlDoc.getElementsByTagNameNS(W_NS, "body")[0];
  const allBlocks = extractBodyBlocks(bodyEl);
  const { subject, bodyBlocks } = extractSubjectAndBodyBlocks(allBlocks, context);

  const inlineAttachments = [];
  const previewDataUris = Object.create(null);
  const mediaPathToCid = new Map();
  const warnings = [];
  const warningSet = new Set();

  function addWarning(msg) {
    if (msg && !warningSet.has(msg)) {
      warningSet.add(msg);
      warnings.push(msg);
    }
  }

  async function resolveInlineImageCid(rId) {
    if (!rId) return null;
    const rel = relsMap.get(rId);
    if (!rel || !rel.target) return null;
    const zipPath = resolveWordMediaZipPath(rel.target);
    if (!zipPath) return null;

    if (mediaPathToCid.has(zipPath)) {
      return mediaPathToCid.get(zipPath);
    }

    const mediaEntry = zip.file(zipPath);
    if (!mediaEntry) return null;
    const mediaBytes = await mediaEntry.async("uint8array");
    const cid = `img${inlineAttachments.length + 1}`;
    const fileName = zipPath.split("/").pop() || `${cid}.png`;
    const contentType = getMimeTypeForFilename(fileName);
    const contentBytes = uint8ArrayToBase64(mediaBytes);

    mediaPathToCid.set(zipPath, cid);
    inlineAttachments.push({
      "@odata.type": "#microsoft.graph.fileAttachment",
      name: fileName,
      contentType,
      contentId: cid,
      isInline: true,
      contentBytes,
    });
    previewDataUris[cid] = `data:${contentType};base64,${contentBytes}`;
    return cid;
  }

  async function renderRunHtml(runEl, inHyperlink = false) {
    const { css, hasUnderline } = getRunInlineStyles(runEl);
    const innerParts = [];
    let hasText = false;

    for (let child = runEl.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1) continue;
      if (child.namespaceURI === W_NS) {
        if (child.localName === "t") {
          const text = child.textContent || "";
          if (text) {
            hasText = true;
            innerParts.push(escapeHtml(text));
          }
        } else if (child.localName === "br" || child.localName === "cr") {
          const brType = child.getAttributeNS(W_NS, "type") || child.getAttribute("w:type");
          if (!brType || brType === "textWrapping") {
            innerParts.push("<br/>");
          }
        } else if (child.localName === "tab") {
          innerParts.push("&emsp;");
        } else if (child.localName === "drawing" || child.localName === "pict") {
          const blips = child.getElementsByTagNameNS(A_NS, "blip");
          const pictImgs = child.getElementsByTagNameNS(V_NS, "imagedata");
          const rIds = [];
          for (let b = 0; b < blips.length; b++) {
            const rid = blips[b].getAttributeNS(R_NS, "embed") || blips[b].getAttribute("r:embed");
            if (rid) rIds.push(rid);
          }
          for (let p = 0; p < pictImgs.length; p++) {
            const rid =
              pictImgs[p].getAttributeNS(R_NS, "id") ||
              pictImgs[p].getAttribute("r:id") ||
              pictImgs[p].getAttribute("o:relid");
            if (rid) rIds.push(rid);
          }
          for (const rid of rIds) {
            const cid = await resolveInlineImageCid(rid);
            if (cid) {
              innerParts.push(
                `<img src="cid:${escapeHtml(cid)}" alt="" style="max-width:600px;width:100%;height:auto;display:block;margin:12px 0;border:0;" />`
              );
            }
          }
        }
      }
    }

    const inner = innerParts.join("");
    if (!inner) return "";
    if (!hasText) return inner;
    const effectiveCss = inHyperlink && hasUnderline ? css : css;
    return effectiveCss ? `<span style="${effectiveCss}">${inner}</span>` : inner;
  }

  async function renderParagraphInnerHtml(pEl) {
    const out = [];
    for (let child = pEl.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1 || child.namespaceURI !== W_NS) continue;
      if (child.localName === "r") {
        out.push(await renderRunHtml(child, false));
      } else if (child.localName === "hyperlink") {
        const rId = child.getAttributeNS(R_NS, "id") || child.getAttribute("r:id") || "";
        const anchor = child.getAttributeNS(W_NS, "anchor") || child.getAttribute("w:anchor") || "";
        const rel = rId ? relsMap.get(rId) : null;
        const target = rel ? rel.target : anchor ? `#${anchor}` : "";

        if (/replace-me|replace-google-folder/i.test(target)) {
          addWarning(`Unreplaced link target (${target})`);
        }

        const linkRuns = getDirectChildRuns(child);
        const linkParts = [];
        for (const r of linkRuns) {
          linkParts.push(await renderRunHtml(r, true));
        }
        const linkInner = linkParts.join("");
        if (!linkInner) continue;

        if (target && isSafePreviewHref(target)) {
          out.push(
            `<a href="${escapeHtml(target)}" target="_blank" rel="noopener noreferrer" style="color:#1d4ed8;text-decoration:underline;">${linkInner}</a>`
          );
        } else {
          out.push(linkInner);
        }
      } else if (child.localName === "smartTag" || child.localName === "ins") {
        for (const r of getDirectChildRuns(child)) {
          out.push(await renderRunHtml(r, false));
        }
      } else if (child.localName === "sdt") {
        const contents = child.getElementsByTagNameNS(W_NS, "sdtContent");
        for (let s = 0; s < contents.length; s++) {
          for (const r of getDirectChildRuns(contents[s])) {
            out.push(await renderRunHtml(r, false));
          }
        }
      }
    }
    return out.join("");
  }

  async function renderTableHtml(tblEl) {
    const rowsHtml = [];
    for (let child = tblEl.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1 || child.namespaceURI !== W_NS || child.localName !== "tr") {
        continue;
      }
      const cellsHtml = [];
      for (let tc = child.firstChild; tc; tc = tc.nextSibling) {
        if (tc.nodeType !== 1 || tc.namespaceURI !== W_NS || tc.localName !== "tc") {
          continue;
        }
        const cellBlocks = [];
        for (let n = tc.firstChild; n; n = n.nextSibling) {
          if (n.nodeType !== 1 || n.namespaceURI !== W_NS) continue;
          if (n.localName === "p") {
            const pInner = await renderParagraphInnerHtml(n);
            cellBlocks.push(
              pInner
                ? `<p style="margin:0 0 8px 0;line-height:1.45;">${pInner}</p>`
                : `<p style="margin:0 0 8px 0;">&nbsp;</p>`
            );
          } else if (n.localName === "tbl") {
            cellBlocks.push(await renderTableHtml(n));
          }
        }
        cellsHtml.push(
          `<td valign="top" style="padding:8px 10px;border:1px solid #d4cdca;vertical-align:top;">${cellBlocks.join("")}</td>`
        );
      }
      if (cellsHtml.length > 0) {
        rowsHtml.push(`<tr>${cellsHtml.join("")}</tr>`);
      }
    }
    return `<table role="presentation" cellpadding="0" cellspacing="0" width="100%" style="border-collapse:collapse;margin:12px 0;width:100%;max-width:640px;">${rowsHtml.join("")}</table>`;
  }

  // Trim trailing empty spacer paragraphs while preserving meaningful breaks
  let endIdx = bodyBlocks.length;
  while (endIdx > 0 && !bodyBlocks[endIdx - 1].text && !bodyBlocks[endIdx - 1].hasBlip) {
    endIdx--;
  }

  const htmlFragments = [];
  const plainLines = [];
  let openListTag = null;
  let consecutiveBlanks = 0;

  function closeOpenList() {
    if (openListTag) {
      htmlFragments.push(`</${openListTag}>`);
      openListTag = null;
    }
  }

  for (let i = 0; i < endIdx; i++) {
    const block = bodyBlocks[i];
    if (block.type === "tbl") {
      closeOpenList();
      consecutiveBlanks = 0;
      htmlFragments.push(await renderTableHtml(block.el));
      if (block.text) plainLines.push(block.text);
      continue;
    }

    if (isDividerLine(block.text) && !block.hasBlip) {
      closeOpenList();
      consecutiveBlanks = 0;
      htmlFragments.push(`<hr style="border:none;border-top:1px solid #d4cdca;margin:14px 0;" />`);
      plainLines.push("---");
      continue;
    }

    const innerHtml = await renderParagraphInnerHtml(block.el);
    if (!innerHtml) {
      closeOpenList();
      consecutiveBlanks++;
      if (consecutiveBlanks <= 1 && htmlFragments.length > 0) {
        htmlFragments.push(`<p style="margin:0 0 10px 0;line-height:1.5;">&nbsp;</p>`);
        plainLines.push("");
      }
      continue;
    }

    consecutiveBlanks = 0;
    if (block.text) plainLines.push(block.text);

    const listInfo = getParagraphListInfo(block.el, numberingMap);
    if (listInfo) {
      if (openListTag !== listInfo.tag) {
        closeOpenList();
        openListTag = listInfo.tag;
        htmlFragments.push(`<${openListTag} style="margin:0 0 12px 0;padding-left:24px;">`);
      }
      htmlFragments.push(`<li style="margin:0 0 6px 0;line-height:1.5;">${innerHtml}</li>`);
      continue;
    }

    closeOpenList();
    const align = getParagraphAlignment(block.el);
    const alignCss = align ? `text-align:${align};` : "";
    htmlFragments.push(
      `<p style="margin:0 0 12px 0;line-height:1.5;${alignCss}">${innerHtml}</p>`
    );
  }
  closeOpenList();

  const plainText = plainLines.join("\n").trim();
  const leftoverSubjectTags = subject.match(/\{\{[^{}]+\}\}/g);
  const leftoverBodyTags = plainText.match(/\{\{[^{}]+\}\}/g);
  const allLeftovers = [
    ...(leftoverSubjectTags || []),
    ...(leftoverBodyTags || []),
  ];
  if (allLeftovers.length > 0) {
    const uniq = Array.from(new Set(allLeftovers));
    addWarning(`Unmerged tag(s): ${uniq.join(", ")}`);
  }

  const htmlBody = [
    `<!DOCTYPE html>`,
    `<html>`,
    `<body style="margin:0;padding:0;font-family:Calibri,Arial,Helvetica,sans-serif;font-size:11pt;color:#1c1917;line-height:1.5;">`,
    `<div style="max-width:660px;margin:0;padding:0;">`,
    ...htmlFragments,
    `</div>`,
    `</body>`,
    `</html>`,
  ].join("\n");

  return {
    subject,
    htmlBody,
    plainText,
    inlineAttachments,
    previewDataUris,
    warnings,
  };
}

function buildPreviewHtmlWithInlineImages(htmlBody, previewDataUris) {
  let out = String(htmlBody || "");
  if (!previewDataUris) return out;
  for (const [cid, dataUri] of Object.entries(previewDataUris)) {
    const escapedCid = cid.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    out = out.replace(new RegExp(`(["'])cid:${escapedCid}\\1`, "g"), `$1${dataUri}$1`);
  }
  return out;
}

function encodeRfc2047Header(text) {
  const s = String(text || "").replace(/[\r\n]+/g, " ").trim();
  if (!s || /^[\x20-\x7e]*$/.test(s)) return s;
  const b64 = uint8ArrayToBase64(utf8StringToBytes(s));
  return `=?UTF-8?B?${b64}?=`;
}

function buildEmlFromQueueItem(item) {
  const toList = Array.isArray(item.toList)
    ? item.toList
    : parseEmailAddressList(item.to || "").valid;
  const ccList = Array.isArray(item.ccList)
    ? item.ccList
    : parseEmailAddressList(item.cc || "").valid;
  const inlineAttachments = Array.isArray(item.inlineAttachments) ? item.inlineAttachments : [];
  const htmlB64 = wrapBase64Lines(uint8ArrayToBase64(utf8StringToBytes(item.htmlBody || "")));

  const headers = [
    `MIME-Version: 1.0`,
    `X-Unsent: 1`,
    `Date: ${new Date().toUTCString()}`,
    `Subject: ${encodeRfc2047Header(item.subject || "Kids Heart Challenge")}`,
    `To: ${toList.join(", ")}`,
  ];
  if (ccList.length > 0) {
    headers.push(`Cc: ${ccList.join(", ")}`);
  }

  if (inlineAttachments.length === 0) {
    return [
      ...headers,
      `Content-Type: text/html; charset="UTF-8"`,
      `Content-Transfer-Encoding: base64`,
      ``,
      htmlB64,
      ``,
    ].join("\r\n");
  }

  const boundary = `----=_KHC_Related_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
  const lines = [
    ...headers,
    `Content-Type: multipart/related; boundary="${boundary}"; type="text/html"`,
    ``,
    `--${boundary}`,
    `Content-Type: text/html; charset="UTF-8"`,
    `Content-Transfer-Encoding: base64`,
    ``,
    htmlB64,
  ];

  for (const att of inlineAttachments) {
    const safeName = String(att.name || "image.png").replace(/[\r\n"]/g, "");
    const safeCid = String(att.contentId || "img1").replace(/[\r\n<>]/g, "");
    const contentType = att.contentType || "image/png";
    lines.push(
      `--${boundary}`,
      `Content-Type: ${contentType}; name="${safeName}"`,
      `Content-Transfer-Encoding: base64`,
      `Content-ID: <${safeCid}>`,
      `Content-Disposition: inline; filename="${safeName}"`,
      ``,
      wrapBase64Lines(att.contentBytes || "")
    );
  }

  lines.push(`--${boundary}--`, ``);
  return lines.join("\r\n");
}
