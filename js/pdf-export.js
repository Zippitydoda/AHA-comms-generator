/* KHC Communication Merge Studio — Client-Side PDF Export Engine */

const PDF_MIME = "application/pdf";
const LETTER_WIDTH_PT = 612;
const LETTER_HEIGHT_PT = 792;
const PDF_BOTTOM_MARGIN_PT = 44;
const PDF_CONTINUATION_TOP_MARGIN_PT = 40;
const PDF_RENDER_SCALE = 2;
const MAX_CANVAS_HEIGHT_PX = 16384;
const PDF_JPEG_QUALITY = 0.92;

function computeSafePageSlices(sectionElement, sectionRect, fullPageHeightPx) {
  const sectionHeightPx = Math.max(
    1,
    Math.ceil(sectionElement.scrollHeight || sectionRect.height || fullPageHeightPx)
  );
  if (sectionHeightPx <= fullPageHeightPx + 12) {
    return [{ startY: 0, endY: sectionHeightPx, topPadPt: 0 }];
  }

  // Collect vertical intervals of individual text lines and images so page breaks never cut through them
  const atomicRanges = [];
  sectionElement.querySelectorAll("img, span").forEach((element) => {
    for (const clientRect of Array.from(element.getClientRects())) {
      if (clientRect.height > 1 && clientRect.width > 1) {
        atomicRanges.push({
          top: clientRect.top - sectionRect.top,
          bottom: clientRect.bottom - sectionRect.top,
        });
      }
    }
  });

  const bottomMarginPx = Math.round(fullPageHeightPx * (PDF_BOTTOM_MARGIN_PT / LETTER_HEIGHT_PT));
  const continuationTopMarginPx = Math.round(
    fullPageHeightPx * (PDF_CONTINUATION_TOP_MARGIN_PT / LETTER_HEIGHT_PT)
  );

  const slices = [];
  let currentY = 0;
  let pageIndex = 0;

  while (currentY < sectionHeightPx - 6) {
    const topPadPt = pageIndex === 0 ? 0 : PDF_CONTINUATION_TOP_MARGIN_PT;
    const maxSlicePx =
      pageIndex === 0
        ? fullPageHeightPx - bottomMarginPx
        : fullPageHeightPx - continuationTopMarginPx - bottomMarginPx;

    let targetEnd = currentY + maxSlicePx;
    if (targetEnd >= sectionHeightPx - 6) {
      slices.push({ startY: currentY, endY: sectionHeightPx, topPadPt });
      break;
    }

    // Snap upward above any text line or image straddling safeEnd (iterate until stable)
    let safeEnd = targetEnd;
    let adjusted = true;
    while (adjusted) {
      adjusted = false;
      for (const item of atomicRanges) {
        const itemHeight = item.bottom - item.top;
        if (
          itemHeight < maxSlicePx * 0.82 &&
          item.top > currentY + 24 &&
          item.top < safeEnd &&
          item.bottom > safeEnd - 2
        ) {
          const nextEnd = Math.floor(item.top - 3);
          if (nextEnd < safeEnd) {
            safeEnd = nextEnd;
            adjusted = true;
          }
        }
      }
    }

    if (safeEnd <= currentY + 24) {
      safeEnd = targetEnd;
    }

    slices.push({ startY: currentY, endY: safeEnd, topPadPt });
    currentY = safeEnd;
    pageIndex++;
  }

  return slices;
}

async function waitForImagesDecoded(container) {
  const imageElements = Array.from(container.querySelectorAll("img"));
  await Promise.all(
    imageElements.map(async (imageElement) => {
      if (!imageElement.complete) {
        await new Promise((resolve) => {
          imageElement.addEventListener("load", resolve, { once: true });
          imageElement.addEventListener("error", resolve, { once: true });
        });
      }
      if (typeof imageElement.decode === "function") {
        try {
          await imageElement.decode();
        } catch (_) {}
      }
    })
  );
}

function collectSectionLinkRects(sectionElement, sectionRect) {
  const linkRects = [];
  sectionElement.querySelectorAll("a[href]").forEach((anchorElement) => {
    const url = (anchorElement.getAttribute("href") || "").trim();
    if (!url || url.startsWith("#") || !/^(https?:\/\/|mailto:)/i.test(url)) return;
    for (const clientRect of Array.from(anchorElement.getClientRects())) {
      if (clientRect.width > 0 && clientRect.height > 0) {
        linkRects.push({
          url,
          xPx: clientRect.left - sectionRect.left,
          yPx: clientRect.top - sectionRect.top,
          wPx: clientRect.width,
          hPx: clientRect.height,
        });
      }
    }
  });
  return linkRects;
}

async function renderDocxToOffscreenDom(renderBytes) {
  const hostElement = document.createElement("div");
  hostElement.style.cssText =
    "position:fixed;left:-12000px;top:0;width:816px;background:#ffffff;color:#000000;z-index:-1;pointer-events:none;";
  const styleHost = document.createElement("div");
  const bodyHost = document.createElement("div");
  hostElement.appendChild(styleHost);
  hostElement.appendChild(bodyHost);
  document.body.appendChild(hostElement);

  try {
    await window.docx.renderAsync(renderBytes, bodyHost, styleHost, {
      className: "docx",
      inWrapper: false,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      useBase64URL: true,
      renderHeaders: true,
      renderFooters: true,
    });

    const sections = Array.from(bodyHost.querySelectorAll("section.docx"));
    const targetSections = sections.length > 0 ? sections : [bodyHost];

    for (const sectionElement of targetSections) {
      sectionElement.style.overflow = "visible";
      sectionElement.style.height = "auto";
      sectionElement.style.background = "#ffffff";
    }

    if (document.fonts && document.fonts.ready) {
      try {
        await document.fonts.ready;
      } catch (_) {}
    }

    await waitForImagesDecoded(bodyHost);
    return { hostEl: hostElement, styleHost, bodyHost, targetSections };
  } catch (err) {
    collectBlobUrlsFromContainers(bodyHost, styleHost).forEach((blobUrl) => {
      try {
        URL.revokeObjectURL(blobUrl);
      } catch (_) {}
    });
    hostElement.remove();
    throw err;
  }
}

async function renderSectionToPdfPages(pdf, sectionElement, isFirstPdfPage) {
  const sectionRect = sectionElement.getBoundingClientRect();
  const sectionWidthPx = Math.max(1, Math.round(sectionRect.width || 816));
  const sectionHeightPx = Math.max(
    1,
    Math.ceil(sectionElement.scrollHeight || sectionRect.height || 1056)
  );
  const pointsPerPixel = LETTER_WIDTH_PT / sectionWidthPx;
  const fullPageHeightPx = Math.round(LETTER_HEIGHT_PT / pointsPerPixel);
  const linkRects = collectSectionLinkRects(sectionElement, sectionRect);
  const slices = computeSafePageSlices(sectionElement, sectionRect, fullPageHeightPx);
  const effectiveScale =
    sectionHeightPx * PDF_RENDER_SCALE > MAX_CANVAS_HEIGHT_PX
      ? Math.max(1, MAX_CANVAS_HEIGHT_PX / sectionHeightPx)
      : PDF_RENDER_SCALE;

  const fullCanvas = await window.html2canvas(sectionElement, {
    scale: effectiveScale,
    backgroundColor: "#ffffff",
    useCORS: true,
    logging: false,
    width: sectionWidthPx,
    height: sectionHeightPx,
    windowWidth: sectionWidthPx,
  });
  const sliceCanvas = document.createElement("canvas");
  let nextIsFirst = isFirstPdfPage;

  try {
    for (const slice of slices) {
      const sliceHeightPx = Math.max(1, slice.endY - slice.startY);
      if (!nextIsFirst) {
        pdf.addPage("letter", "portrait");
      }
      nextIsFirst = false;

      sliceCanvas.width = Math.round(sectionWidthPx * effectiveScale);
      sliceCanvas.height = Math.round(sliceHeightPx * effectiveScale);
      const ctx = sliceCanvas.getContext("2d");
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
      ctx.drawImage(
        fullCanvas,
        0,
        Math.round(slice.startY * effectiveScale),
        sliceCanvas.width,
        sliceCanvas.height,
        0,
        0,
        sliceCanvas.width,
        sliceCanvas.height
      );

      const imageDataUrl = sliceCanvas.toDataURL("image/jpeg", PDF_JPEG_QUALITY);
      const sliceHeightPt = Math.min(
        LETTER_HEIGHT_PT - slice.topPadPt,
        sliceHeightPx * pointsPerPixel
      );
      pdf.addImage(
        imageDataUrl,
        "JPEG",
        0,
        slice.topPadPt,
        LETTER_WIDTH_PT,
        sliceHeightPt,
        undefined,
        "FAST"
      );

      // Overlay clickable PDF hyperlink annotations for links on this page slice
      for (const linkRect of linkRects) {
        const midpointY = linkRect.yPx + linkRect.hPx / 2;
        if (midpointY >= slice.startY && midpointY <= slice.endY) {
          const linkXPt = linkRect.xPx * pointsPerPixel;
          const linkYPt = slice.topPadPt + (linkRect.yPx - slice.startY) * pointsPerPixel;
          const linkWidthPt = linkRect.wPx * pointsPerPixel;
          const linkHeightPt = linkRect.hPx * pointsPerPixel;
          pdf.link(linkXPt, linkYPt, linkWidthPt, linkHeightPt, { url: linkRect.url });
        }
      }
    }
  } finally {
    sliceCanvas.width = 0;
    sliceCanvas.height = 0;
    fullCanvas.width = 0;
    fullCanvas.height = 0;
  }

  return nextIsFirst;
}

async function generatePdfFromDocxBytes(docxBytes, { stripEmailHeaderBlock = false } = {}) {
  if (typeof window.html2canvas === "undefined" || !window.jspdf || !window.jspdf.jsPDF) {
    throw new Error("PDF libraries (html2canvas / jsPDF) are not loaded.");
  }

  const renderBytes = stripEmailHeaderBlock
    ? await stripSchoolEmailHeaderBlockFromDocx(docxBytes)
    : docxBytes;

  const { hostEl, styleHost, bodyHost, targetSections } = await renderDocxToOffscreenDom(
    renderBytes
  );

  try {
    const { jsPDF } = window.jspdf;
    const pdf = new jsPDF({
      orientation: "portrait",
      unit: "pt",
      format: "letter",
      compress: true,
    });

    let isFirstPdfPage = true;
    for (const sectionElement of targetSections) {
      isFirstPdfPage = await renderSectionToPdfPages(pdf, sectionElement, isFirstPdfPage);
    }

    return new Uint8Array(pdf.output("arraybuffer"));
  } finally {
    collectBlobUrlsFromContainers(bodyHost, styleHost).forEach((blobUrl) => {
      try {
        URL.revokeObjectURL(blobUrl);
      } catch (_) {}
    });
    hostEl.remove();
  }
}
