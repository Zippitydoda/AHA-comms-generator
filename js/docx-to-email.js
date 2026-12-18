/* KHC Communication Merge Studio — Pure-JS Merged .docx → Outlook HTML + Inline Images + .eml */

const DRAWINGML_NAMESPACE = "http://schemas.openxmlformats.org/drawingml/2006/main";
const RELATIONSHIPS_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const VML_NAMESPACE = "urn:schemas-microsoft-com:vml";

const MIME_TYPE_BY_EXTENSION = {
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
  const byteLength = bytes.length;
  const parts = [];
  for (let i = 0; i < byteLength; i += 3) {
    const firstByte = bytes[i];
    const hasSecondByte = i + 1 < byteLength;
    const hasThirdByte = i + 2 < byteLength;
    const secondByte = hasSecondByte ? bytes[i + 1] : 0;
    const thirdByte = hasThirdByte ? bytes[i + 2] : 0;
    const triplet = (firstByte << 16) | (secondByte << 8) | thirdByte;
    parts.push(
      BASE64_CHARS[(triplet >> 18) & 63],
      BASE64_CHARS[(triplet >> 12) & 63],
      hasSecondByte ? BASE64_CHARS[(triplet >> 6) & 63] : "=",
      hasThirdByte ? BASE64_CHARS[triplet & 63] : "="
    );
  }
  return parts.join("");
}

function utf8StringToBytes(inputString) {
  return new TextEncoder().encode(String(inputString || ""));
}

function wrapBase64Lines(base64String, maxLineLength = 76) {
  if (!base64String) return "";
  const chunks = [];
  for (let i = 0; i < base64String.length; i += maxLineLength) {
    chunks.push(base64String.slice(i, i + maxLineLength));
  }
  return chunks.join("\r\n");
}

function resolveWordMediaZipPath(target) {
  let cleanedTarget = String(target || "").replace(/\\/g, "/").trim();
  if (!cleanedTarget) return "";
  if (cleanedTarget.startsWith("/")) {
    cleanedTarget = cleanedTarget.replace(/^\/+/, "");
  } else {
    cleanedTarget = cleanedTarget.replace(/^\.\//, "");
    if (!/^word\//i.test(cleanedTarget)) {
      cleanedTarget = `word/${cleanedTarget}`;
    }
  }
  return cleanedTarget;
}

function getMimeTypeForFilename(filePath) {
  const extensionMatch = String(filePath || "").toLowerCase().match(/\.([a-z0-9]+)$/);
  const fileExtension = extensionMatch ? extensionMatch[1] : "";
  return MIME_TYPE_BY_EXTENSION[fileExtension] || "application/octet-stream";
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
  const xmlDocument = new DOMParser().parseFromString(relsXmlString, "application/xml");
  assertNoXmlParseError(xmlDocument);
  const relationshipElements = xmlDocument.getElementsByTagName("Relationship");
  for (let i = 0; i < relationshipElements.length; i++) {
    const relationshipElement = relationshipElements[i];
    const id = relationshipElement.getAttribute("Id");
    if (!id) continue;
    map.set(id, {
      id,
      type: relationshipElement.getAttribute("Type") || "",
      target: relationshipElement.getAttribute("Target") || "",
      targetMode: relationshipElement.getAttribute("TargetMode") || "",
    });
  }
  return map;
}

function parseNumberingFormats(numberingXmlString) {
  const map = new Map(); // `${numberingId}:${indentLevel}` -> "ul" | "ol"
  if (!numberingXmlString) return map;
  const xmlDocument = new DOMParser().parseFromString(numberingXmlString, "application/xml");
  assertNoXmlParseError(xmlDocument);

  const abstractFormats = new Map();
  const abstractNumberingNodes = xmlDocument.getElementsByTagNameNS(
    WORD_XML_NAMESPACE,
    "abstractNum"
  );
  for (let i = 0; i < abstractNumberingNodes.length; i++) {
    const abstractNode = abstractNumberingNodes[i];
    const abstractNumberingId = getWAttr(abstractNode, "abstractNumId");
    if (!abstractNumberingId) continue;
    const levelNodes = abstractNode.getElementsByTagNameNS(WORD_XML_NAMESPACE, "lvl");
    for (let j = 0; j < levelNodes.length; j++) {
      const levelNode = levelNodes[j];
      const indentLevel = getWAttr(levelNode, "ilvl") || "0";
      const formatElement = levelNode.getElementsByTagNameNS(WORD_XML_NAMESPACE, "numFmt")[0];
      const formatValue = formatElement ? getWAttr(formatElement, "val") : "";
      abstractFormats.set(
        `${abstractNumberingId}:${indentLevel}`,
        formatValue.toLowerCase() === "bullet" ? "ul" : "ol"
      );
    }
  }

  const numberingNodes = xmlDocument.getElementsByTagNameNS(WORD_XML_NAMESPACE, "num");
  for (let i = 0; i < numberingNodes.length; i++) {
    const numberingNode = numberingNodes[i];
    const numberingId = getWAttr(numberingNode, "numId");
    if (!numberingId) continue;
    const abstractRefElement = numberingNode.getElementsByTagNameNS(
      WORD_XML_NAMESPACE,
      "abstractNumId"
    )[0];
    const abstractNumberingId = abstractRefElement ? getWAttr(abstractRefElement, "val") : "";
    if (!abstractNumberingId) continue;
    for (let indentLevel = 0; indentLevel <= 8; indentLevel++) {
      const key = `${abstractNumberingId}:${indentLevel}`;
      if (abstractFormats.has(key)) {
        map.set(`${numberingId}:${indentLevel}`, abstractFormats.get(key));
      }
    }
  }

  return map;
}

function getParagraphRawText(paragraphElement) {
  let collectedText = "";
  for (let child = paragraphElement.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1 || child.namespaceURI !== WORD_XML_NAMESPACE) continue;
    if (child.localName === "r") {
      collectedText += getRunText(child);
    } else if (
      child.localName === "hyperlink" ||
      child.localName === "smartTag" ||
      child.localName === "ins"
    ) {
      for (const runElement of getDirectChildRuns(child)) {
        collectedText += getRunText(runElement);
      }
    } else if (child.localName === "sdt") {
      const contents = child.getElementsByTagNameNS(WORD_XML_NAMESPACE, "sdtContent");
      for (let contentIndex = 0; contentIndex < contents.length; contentIndex++) {
        for (const runElement of getDirectChildRuns(contents[contentIndex])) {
          collectedText += getRunText(runElement);
        }
      }
    }
  }
  return collectedText.replace(/\s+/g, " ").trim();
}

function extractBodyBlocks(bodyElement) {
  const blocks = [];
  if (!bodyElement) return blocks;

  function visitContainer(containerElement) {
    for (let child = containerElement.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1 || child.namespaceURI !== WORD_XML_NAMESPACE) continue;
      if (child.localName === "p") {
        const text = getParagraphRawText(child);
        const hasBlip =
          child.getElementsByTagNameNS(DRAWINGML_NAMESPACE, "blip").length > 0 ||
          child.getElementsByTagNameNS(VML_NAMESPACE, "imagedata").length > 0;
        blocks.push({ type: "p", el: child, text, hasBlip });
      } else if (child.localName === "tbl") {
        const text = (child.textContent || "").replace(/\s+/g, " ").trim();
        const hasBlip =
          child.getElementsByTagNameNS(DRAWINGML_NAMESPACE, "blip").length > 0 ||
          child.getElementsByTagNameNS(VML_NAMESPACE, "imagedata").length > 0;
        blocks.push({ type: "tbl", el: child, text, hasBlip });
      } else if (child.localName === "sdt") {
        const contents = child.getElementsByTagNameNS(WORD_XML_NAMESPACE, "sdtContent");
        for (let i = 0; i < contents.length; i++) {
          visitContainer(contents[i]);
        }
      }
    }
  }

  visitContainer(bodyElement);
  return blocks;
}

function isBlankBlock(block) {
  return !block.text && !block.hasBlip;
}

function skipBlankBlocks(blocks, startIndex) {
  let blockIndex = startIndex;
  while (blockIndex < blocks.length && isBlankBlock(blocks[blockIndex])) {
    blockIndex++;
  }
  return blockIndex;
}

function advancePastLeadingDivider(blocks, startIndex) {
  let blockIndex = skipBlankBlocks(blocks, startIndex);
  if (blockIndex < blocks.length && isDividerLine(blocks[blockIndex].text)) {
    blockIndex++;
  }
  return blockIndex;
}

function readSubjectAt(blocks, blockIndex) {
  const subjectMatch = blocks[blockIndex].text.match(/^subject\s*:\s*(.*)$/i);
  if (!subjectMatch) return null;
  const inline = subjectMatch[1].trim();
  if (inline) {
    return { subject: inline, afterSubjectIdx: blockIndex + 1 };
  }
  const nextIndex = skipBlankBlocks(blocks, blockIndex + 1);
  if (
    nextIndex < blocks.length &&
    blocks[nextIndex].type === "p" &&
    blocks[nextIndex].text &&
    !isDividerLine(blocks[nextIndex].text)
  ) {
    return { subject: blocks[nextIndex].text.trim(), afterSubjectIdx: nextIndex + 1 };
  }
  return { subject: "", afterSubjectIdx: blockIndex + 1 };
}

function matchLeadingSubject(blocks, firstNonBlankIndex) {
  if (blocks[firstNonBlankIndex].type !== "p") return null;
  const parsed = readSubjectAt(blocks, firstNonBlankIndex);
  if (!parsed || !parsed.subject) return null;
  const bodyStart = advancePastLeadingDivider(blocks, parsed.afterSubjectIdx);
  return { subject: parsed.subject, bodyBlocks: blocks.slice(bodyStart) };
}

function matchPackageHeaderBlock(blocks, firstNonBlankIndex) {
  const scanLimit = Math.min(blocks.length, firstNonBlankIndex + 7);
  let sawTopDivider = false;
  let subjectIndex = -1;
  for (let i = firstNonBlankIndex; i < scanLimit; i++) {
    const block = blocks[i];
    if (block.type !== "p" || isGreetingLine(block.text)) break;
    if (isDividerLine(block.text)) {
      sawTopDivider = true;
      continue;
    }
    if (sawTopDivider && /^subject\s*:/i.test(block.text)) {
      subjectIndex = i;
      break;
    }
  }
  if (subjectIndex === -1) return null;

  const parsed = readSubjectAt(blocks, subjectIndex);
  if (!parsed || !parsed.subject) return null;
  const bodyStart = advancePastLeadingDivider(blocks, parsed.afterSubjectIdx);
  return { subject: parsed.subject, bodyBlocks: blocks.slice(bodyStart) };
}

function matchTitleBeforeGreeting(blocks, firstNonBlankIndex) {
  const firstBlock = blocks[firstNonBlankIndex];
  if (
    firstBlock.type !== "p" ||
    firstBlock.hasBlip ||
    firstBlock.text.length > 120 ||
    isGreetingLine(firstBlock.text)
  ) {
    return null;
  }

  const nextIndex = skipBlankBlocks(blocks, firstNonBlankIndex + 1);
  const nextIsGreeting = nextIndex < blocks.length && isGreetingLine(blocks[nextIndex].text);
  const looksLikeTitleHeading =
    /^[A-Z0-9\s#&'—–-]+$/.test(firstBlock.text) ||
    /\b(?:khc\s*email\s*#?\d+|staff\s*email|kickoff\s*reminder|social\s*media|communication\s*plan)\b/i.test(
      firstBlock.text
    );
  if (!nextIsGreeting && !looksLikeTitleHeading) return null;

  return {
    subject: firstBlock.text.trim(),
    bodyBlocks: blocks.slice(firstNonBlankIndex + 1),
  };
}

function extractSubjectAndBodyBlocks(blocks, context = {}) {
  const firstNonBlankIndex = skipBlankBlocks(blocks, 0);
  if (firstNonBlankIndex >= blocks.length) {
    return {
      subject: buildFallbackEmailSubject(context.schoolName, context.templateName),
      bodyBlocks: [],
    };
  }

  return (
    matchLeadingSubject(blocks, firstNonBlankIndex) ||
    matchPackageHeaderBlock(blocks, firstNonBlankIndex) ||
    matchTitleBeforeGreeting(blocks, firstNonBlankIndex) || {
      subject: buildFallbackEmailSubject(context.schoolName, context.templateName),
      bodyBlocks: blocks.slice(firstNonBlankIndex),
    }
  );
}

function getRunInlineStyles(runElement) {
  let runPropertiesElement = null;
  for (let child = runElement.firstChild; child; child = child.nextSibling) {
    if (
      child.nodeType === 1 &&
      child.namespaceURI === WORD_XML_NAMESPACE &&
      child.localName === "rPr"
    ) {
      runPropertiesElement = child;
      break;
    }
  }
  if (!runPropertiesElement) return "";

  const styles = [];
  for (let child = runPropertiesElement.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1 || child.namespaceURI !== WORD_XML_NAMESPACE) continue;
    const attributeValue = getWAttr(child, "val");
    const isOff = attributeValue === "0" || attributeValue === "false" || attributeValue === "none";

    if (child.localName === "b" && !isOff) {
      styles.push("font-weight:700");
    } else if (child.localName === "i" && !isOff) {
      styles.push("font-style:italic");
    } else if (child.localName === "u" && !isOff) {
      styles.push("text-decoration:underline");
    } else if (child.localName === "color" && /^[0-9a-fA-F]{6}$/.test(attributeValue)) {
      const upperHexColor = attributeValue.toUpperCase();
      if (upperHexColor !== "000000" && upperHexColor !== "AUTO") {
        styles.push(`color:#${upperHexColor}`);
      }
    } else if (child.localName === "sz" && /^\d+$/.test(attributeValue)) {
      const halfPoints = Number(attributeValue);
      // Skip 10pt-13pt body sizes so the email wrapper's 11pt base governs normal prose
      if (halfPoints < 20 || halfPoints > 26) {
        const fontSizePoints = (halfPoints / 2).toFixed(1).replace(/\.0$/, "");
        styles.push(`font-size:${fontSizePoints}pt`);
      }
    }
  }

  return styles.join(";");
}

function getParagraphListInfo(paragraphElement, numberingMap) {
  const numberingPropsElement = paragraphElement.getElementsByTagNameNS(
    WORD_XML_NAMESPACE,
    "numPr"
  )[0];
  if (!numberingPropsElement) return null;
  const numberingIdElement = numberingPropsElement.getElementsByTagNameNS(
    WORD_XML_NAMESPACE,
    "numId"
  )[0];
  const indentLevelElement = numberingPropsElement.getElementsByTagNameNS(
    WORD_XML_NAMESPACE,
    "ilvl"
  )[0];
  const numberingId = numberingIdElement ? getWAttr(numberingIdElement, "val") : "";
  const indentLevel = (indentLevelElement ? getWAttr(indentLevelElement, "val") : "") || "0";
  if (!numberingId || numberingId === "0") return null;
  const tag =
    numberingMap.get(`${numberingId}:${indentLevel}`) ||
    numberingMap.get(`${numberingId}:0`) ||
    "ul";
  return { tag, numId: numberingId, ilvl: indentLevel };
}

function getParagraphAlignment(paragraphElement) {
  const paragraphPropsElement = paragraphElement.getElementsByTagNameNS(
    WORD_XML_NAMESPACE,
    "pPr"
  )[0];
  if (!paragraphPropsElement) return "";
  const justificationElement = paragraphPropsElement.getElementsByTagNameNS(
    WORD_XML_NAMESPACE,
    "jc"
  )[0];
  const alignmentValue = justificationElement
    ? getWAttr(justificationElement, "val").toLowerCase()
    : "";
  if (alignmentValue === "center" || alignmentValue === "right") return alignmentValue;
  return "";
}

async function resolveInlineImageCid(conversionContext, relationshipId) {
  if (!relationshipId) return null;
  const relationship = conversionContext.relsMap.get(relationshipId);
  if (!relationship || !relationship.target) return null;
  const zipPath = resolveWordMediaZipPath(relationship.target);
  if (!zipPath) return null;

  if (conversionContext.mediaPathToCid.has(zipPath)) {
    return conversionContext.mediaPathToCid.get(zipPath);
  }

  const mediaEntry = conversionContext.zip.file(zipPath);
  if (!mediaEntry) return null;
  const mediaBytes = await mediaEntry.async("uint8array");
  const contentId = `img${conversionContext.inlineAttachments.length + 1}`;
  const fileName = zipPath.split("/").pop() || `${contentId}.png`;
  const contentType = getMimeTypeForFilename(fileName);
  const contentBytes = uint8ArrayToBase64(mediaBytes);

  conversionContext.mediaPathToCid.set(zipPath, contentId);
  conversionContext.inlineAttachments.push({
    "@odata.type": "#microsoft.graph.fileAttachment",
    name: fileName,
    contentType,
    contentId,
    isInline: true,
    contentBytes,
  });
  conversionContext.previewDataUris[contentId] = `data:${contentType};base64,${contentBytes}`;
  return contentId;
}

async function renderRunHtml(conversionContext, runElement) {
  const inlineCss = getRunInlineStyles(runElement);
  const innerParts = [];
  let hasText = false;

  for (let child = runElement.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1 || child.namespaceURI !== WORD_XML_NAMESPACE) continue;
    if (child.localName === "t") {
      const text = child.textContent || "";
      if (text) {
        hasText = true;
        innerParts.push(escapeHtml(text));
      }
    } else if (child.localName === "br" || child.localName === "cr") {
      const breakType = getWAttr(child, "type");
      if (!breakType || breakType === "textWrapping") {
        innerParts.push("<br/>");
      }
    } else if (child.localName === "tab") {
      innerParts.push("&emsp;");
    } else if (child.localName === "drawing" || child.localName === "pict") {
      const blipElements = child.getElementsByTagNameNS(DRAWINGML_NAMESPACE, "blip");
      const vmlImageElements = child.getElementsByTagNameNS(VML_NAMESPACE, "imagedata");
      const relationshipIds = [];
      for (let blipIndex = 0; blipIndex < blipElements.length; blipIndex++) {
        const relationshipId = getXmlAttr(
          blipElements[blipIndex],
          RELATIONSHIPS_NAMESPACE,
          "r",
          "embed"
        );
        if (relationshipId) relationshipIds.push(relationshipId);
      }
      for (let vmlImageIndex = 0; vmlImageIndex < vmlImageElements.length; vmlImageIndex++) {
        const relationshipId =
          getXmlAttr(vmlImageElements[vmlImageIndex], RELATIONSHIPS_NAMESPACE, "r", "id") ||
          vmlImageElements[vmlImageIndex].getAttribute("o:relid") ||
          "";
        if (relationshipId) relationshipIds.push(relationshipId);
      }
      for (const relationshipId of relationshipIds) {
        const contentId = await resolveInlineImageCid(conversionContext, relationshipId);
        if (contentId) {
          innerParts.push(
            `<img src="cid:${escapeHtml(contentId)}" alt="" style="max-width:600px;width:100%;height:auto;display:block;margin:12px 0;border:0;" />`
          );
        }
      }
    }
  }

  const inner = innerParts.join("");
  if (!inner) return "";
  if (!hasText) return inner;
  return inlineCss ? `<span style="${inlineCss}">${inner}</span>` : inner;
}

async function renderParagraphInnerHtml(conversionContext, paragraphElement) {
  const collectedParts = [];
  for (let child = paragraphElement.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1 || child.namespaceURI !== WORD_XML_NAMESPACE) continue;
    if (child.localName === "r") {
      collectedParts.push(await renderRunHtml(conversionContext, child));
    } else if (child.localName === "hyperlink") {
      const relationshipId = getXmlAttr(child, RELATIONSHIPS_NAMESPACE, "r", "id");
      const anchor = getWAttr(child, "anchor");
      const relationship = relationshipId ? conversionContext.relsMap.get(relationshipId) : null;
      const target = relationship ? relationship.target : anchor ? `#${anchor}` : "";

      const unreplacedTarget = Object.values(HYPERLINK_PLACEHOLDER_TARGETS).some((placeholderUrl) =>
        target.toLowerCase().includes(placeholderUrl.replace(/^https?:\/\//, ""))
      );
      if (unreplacedTarget) {
        conversionContext.addWarning(`Unreplaced link target (${target})`);
      }

      const linkParts = [];
      for (const runElement of getDirectChildRuns(child)) {
        linkParts.push(await renderRunHtml(conversionContext, runElement));
      }
      const linkInner = linkParts.join("");
      if (!linkInner) continue;

      if (target && isSafePreviewHref(target)) {
        collectedParts.push(
          `<a href="${escapeHtml(target)}" target="_blank" rel="noopener noreferrer" style="color:#1d4ed8;text-decoration:underline;">${linkInner}</a>`
        );
      } else {
        collectedParts.push(linkInner);
      }
    } else if (child.localName === "smartTag" || child.localName === "ins") {
      for (const runElement of getDirectChildRuns(child)) {
        collectedParts.push(await renderRunHtml(conversionContext, runElement));
      }
    } else if (child.localName === "sdt") {
      const contents = child.getElementsByTagNameNS(WORD_XML_NAMESPACE, "sdtContent");
      for (let contentIndex = 0; contentIndex < contents.length; contentIndex++) {
        for (const runElement of getDirectChildRuns(contents[contentIndex])) {
          collectedParts.push(await renderRunHtml(conversionContext, runElement));
        }
      }
    }
  }
  return collectedParts.join("");
}

async function renderTableHtml(conversionContext, tableElement) {
  const rowsHtml = [];
  for (let child = tableElement.firstChild; child; child = child.nextSibling) {
    if (
      child.nodeType !== 1 ||
      child.namespaceURI !== WORD_XML_NAMESPACE ||
      child.localName !== "tr"
    ) {
      continue;
    }
    const cellsHtml = [];
    for (
      let cellElement = child.firstChild;
      cellElement;
      cellElement = cellElement.nextSibling
    ) {
      if (
        cellElement.nodeType !== 1 ||
        cellElement.namespaceURI !== WORD_XML_NAMESPACE ||
        cellElement.localName !== "tc"
      ) {
        continue;
      }
      const cellBlocks = [];
      for (
        let cellChild = cellElement.firstChild;
        cellChild;
        cellChild = cellChild.nextSibling
      ) {
        if (cellChild.nodeType !== 1 || cellChild.namespaceURI !== WORD_XML_NAMESPACE) continue;
        if (cellChild.localName === "p") {
          const paragraphInnerHtml = await renderParagraphInnerHtml(conversionContext, cellChild);
          cellBlocks.push(
            paragraphInnerHtml
              ? `<p style="margin:0 0 8px 0;line-height:1.45;">${paragraphInnerHtml}</p>`
              : `<p style="margin:0 0 8px 0;">&nbsp;</p>`
          );
        } else if (cellChild.localName === "tbl") {
          cellBlocks.push(await renderTableHtml(conversionContext, cellChild));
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

async function renderBodyBlocksToEmail(conversionContext, bodyBlocks) {
  let endIndex = bodyBlocks.length;
  while (endIndex > 0 && isBlankBlock(bodyBlocks[endIndex - 1])) {
    endIndex--;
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

  for (let i = 0; i < endIndex; i++) {
    const block = bodyBlocks[i];
    if (block.type === "tbl") {
      closeOpenList();
      consecutiveBlanks = 0;
      htmlFragments.push(await renderTableHtml(conversionContext, block.el));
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

    const innerHtml = await renderParagraphInnerHtml(conversionContext, block.el);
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

    const listInfo = getParagraphListInfo(block.el, conversionContext.numberingMap);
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
    const alignment = getParagraphAlignment(block.el);
    const alignmentCss = alignment ? `text-align:${alignment};` : "";
    htmlFragments.push(
      `<p style="margin:0 0 12px 0;line-height:1.5;${alignmentCss}">${innerHtml}</p>`
    );
  }
  closeOpenList();

  return {
    htmlFragments,
    plainText: plainLines.join("\n").trim(),
  };
}

async function convertMergedDocxToEmail(docxBytes, context = {}) {
  const zip = await JSZip.loadAsync(docxBytes);
  const documentXmlEntry = zip.file("word/document.xml");
  if (!documentXmlEntry) {
    throw new Error("Merged .docx is missing word/document.xml.");
  }

  const xmlDocument = new DOMParser().parseFromString(
    await documentXmlEntry.async("string"),
    "application/xml"
  );
  assertNoXmlParseError(xmlDocument);

  const relsXmlEntry = zip.file("word/_rels/document.xml.rels");
  const relationshipsMap = relsXmlEntry
    ? parseDocumentRelsMap(await relsXmlEntry.async("string"))
    : new Map();

  const numberingXmlEntry = zip.file("word/numbering.xml");
  const numberingMap = numberingXmlEntry
    ? parseNumberingFormats(await numberingXmlEntry.async("string"))
    : new Map();

  const bodyElement = xmlDocument.getElementsByTagNameNS(WORD_XML_NAMESPACE, "body")[0];
  const allBlocks = extractBodyBlocks(bodyElement);
  const { subject, bodyBlocks } = extractSubjectAndBodyBlocks(allBlocks, context);

  const warnings = [];
  const warningSet = new Set();
  const conversionContext = {
    zip,
    relsMap: relationshipsMap,
    numberingMap,
    inlineAttachments: [],
    previewDataUris: Object.create(null),
    mediaPathToCid: new Map(),
    addWarning(warningMessage) {
      if (warningMessage && !warningSet.has(warningMessage)) {
        warningSet.add(warningMessage);
        warnings.push(warningMessage);
      }
    },
  };

  const { htmlFragments, plainText } = await renderBodyBlocksToEmail(conversionContext, bodyBlocks);
  const allLeftovers = [
    ...(subject.match(MERGE_TOKEN_RE) || []),
    ...(plainText.match(MERGE_TOKEN_RE) || []),
  ];
  if (allLeftovers.length > 0) {
    conversionContext.addWarning(
      `Unmerged tag(s): ${Array.from(new Set(allLeftovers)).join(", ")}`
    );
  }

  const htmlBody = [
    `<!DOCTYPE html>`,
    `<html>`,
    `<body style="margin:0;padding:0;font-family:Calibri,Arial,Helvetica,sans-serif;font-size:11pt;color:#1c1917;line-height:1.5;">`,
    `<div style="max-width:660px;margin:0;padding:0;font-family:Calibri,Arial,Helvetica,sans-serif;font-size:11pt;color:#1c1917;line-height:1.5;">`,
    ...htmlFragments,
    `</div>`,
    `</body>`,
    `</html>`,
  ].join("\n");

  return {
    subject,
    htmlBody,
    plainText,
    inlineAttachments: conversionContext.inlineAttachments,
    previewDataUris: conversionContext.previewDataUris,
    warnings,
  };
}

function buildPreviewHtmlWithInlineImages(htmlBody, previewDataUris) {
  let renderedHtml = String(htmlBody || "");
  if (!previewDataUris) return renderedHtml;
  for (const [contentId, dataUri] of Object.entries(previewDataUris)) {
    const escapedCid = contentId.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    renderedHtml = renderedHtml.replace(new RegExp(`(["'])cid:${escapedCid}\\1`, "g"), `$1${dataUri}$1`);
  }
  return renderedHtml;
}

function encodeRfc2047Header(text) {
  const sanitizedHeader = String(text || "").replace(/[\r\n]+/g, " ").trim();
  if (!sanitizedHeader || /^[\x20-\x7e]*$/.test(sanitizedHeader)) return sanitizedHeader;
  const encodedBase64 = uint8ArrayToBase64(utf8StringToBytes(sanitizedHeader));
  return `=?UTF-8?B?${encodedBase64}?=`;
}

function buildEmlFromQueueItem(item) {
  const toList = Array.isArray(item.toList)
    ? item.toList
    : parseEmailAddressList(item.to || "").valid;
  const ccList = Array.isArray(item.ccList)
    ? item.ccList
    : parseEmailAddressList(item.cc || "").valid;
  const inlineAttachments = Array.isArray(item.inlineAttachments) ? item.inlineAttachments : [];
  const encodedHtmlBody = wrapBase64Lines(
    uint8ArrayToBase64(utf8StringToBytes(item.htmlBody || ""))
  );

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
      encodedHtmlBody,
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
    encodedHtmlBody,
  ];

  for (const attachment of inlineAttachments) {
    const safeName = String(attachment.name || "image.png").replace(/[\r\n"]/g, "");
    const safeContentId = String(attachment.contentId || "img1").replace(/[\r\n<>]/g, "");
    const contentType = attachment.contentType || "image/png";
    lines.push(
      `--${boundary}`,
      `Content-Type: ${contentType}; name="${safeName}"`,
      `Content-Transfer-Encoding: base64`,
      `Content-ID: <${safeContentId}>`,
      `Content-Disposition: inline; filename="${safeName}"`,
      ``,
      wrapBase64Lines(attachment.contentBytes || "")
    );
  }

  lines.push(`--${boundary}--`, ``);
  return lines.join("\r\n");
}
