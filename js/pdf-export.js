/* KHC Communication Merge Studio — Client-Side PDF Export Engine */

const PDF_MIME = "application/pdf";
const LETTER_WIDTH_PT = 612;
const LETTER_HEIGHT_PT = 792;
const PDF_BOTTOM_MARGIN_PT = 44;
const PDF_CONT_TOP_MARGIN_PT = 40;
const PDF_RENDER_SCALE = 2;
const MAX_CANVAS_HEIGHT_PX = 16384;
const PDF_JPEG_QUALITY = 0.92;

function computeSafePageSlices(sec, secRect, fullPagePx) {
  const secHeightPx = Math.max(1, Math.ceil(sec.scrollHeight || secRect.height || fullPagePx));
  if (secHeightPx <= fullPagePx + 12) {
    return [{ startY: 0, endY: secHeightPx, topPadPt: 0 }];
  }

  // Collect vertical intervals of individual text lines and images so page breaks never cut through them
  const atomicRanges = [];
  sec.querySelectorAll("img, span").forEach((el) => {
    for (const r of Array.from(el.getClientRects())) {
      if (r.height > 1 && r.width > 1) {
        atomicRanges.push({
          top: r.top - secRect.top,
          bottom: r.bottom - secRect.top,
        });
      }
    }
  });

  const bottomMarginPx = Math.round(fullPagePx * (PDF_BOTTOM_MARGIN_PT / LETTER_HEIGHT_PT));
  const contTopMarginPx = Math.round(fullPagePx * (PDF_CONT_TOP_MARGIN_PT / LETTER_HEIGHT_PT));

  const slices = [];
  let curY = 0;
  let pageIndex = 0;

  while (curY < secHeightPx - 6) {
    const topPadPt = pageIndex === 0 ? 0 : PDF_CONT_TOP_MARGIN_PT;
    const maxSlicePx =
      pageIndex === 0
        ? fullPagePx - bottomMarginPx
        : fullPagePx - contTopMarginPx - bottomMarginPx;

    let targetEnd = curY + maxSlicePx;
    if (targetEnd >= secHeightPx - 6) {
      slices.push({ startY: curY, endY: secHeightPx, topPadPt });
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
          item.top > curY + 24 &&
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

    if (safeEnd <= curY + 24) {
      safeEnd = targetEnd;
    }

    slices.push({ startY: curY, endY: safeEnd, topPadPt });
    curY = safeEnd;
    pageIndex++;
  }

  return slices;
}

async function waitForImagesDecoded(container) {
  const imgs = Array.from(container.querySelectorAll("img"));
  await Promise.all(
    imgs.map(async (img) => {
      if (!img.complete) {
        await new Promise((resolve) => {
          img.addEventListener("load", resolve, { once: true });
          img.addEventListener("error", resolve, { once: true });
        });
      }
      if (typeof img.decode === "function") {
        try {
          await img.decode();
        } catch (_) {}
      }
    })
  );
}

function collectSectionLinkRects(sec, secRect) {
  const linkRects = [];
  sec.querySelectorAll("a[href]").forEach((a) => {
    const url = (a.getAttribute("href") || "").trim();
    if (!url || url.startsWith("#") || !/^(https?:\/\/|mailto:)/i.test(url)) return;
    for (const r of Array.from(a.getClientRects())) {
      if (r.width > 0 && r.height > 0) {
        linkRects.push({
          url,
          xPx: r.left - secRect.left,
          yPx: r.top - secRect.top,
          wPx: r.width,
          hPx: r.height,
        });
      }
    }
  });
  return linkRects;
}

async function renderDocxToOffscreenDom(renderBytes) {
  const hostEl = document.createElement("div");
  hostEl.style.cssText =
    "position:fixed;left:-12000px;top:0;width:816px;background:#ffffff;color:#000000;z-index:-1;pointer-events:none;";
  const styleHost = document.createElement("div");
  const bodyHost = document.createElement("div");
  hostEl.appendChild(styleHost);
  hostEl.appendChild(bodyHost);
  document.body.appendChild(hostEl);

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

    for (const sec of targetSections) {
      sec.style.overflow = "visible";
      sec.style.height = "auto";
      sec.style.background = "#ffffff";
    }

    if (document.fonts && document.fonts.ready) {
      try {
        await document.fonts.ready;
      } catch (_) {}
    }

    await waitForImagesDecoded(bodyHost);
    return { hostEl, styleHost, bodyHost, targetSections };
  } catch (err) {
    collectBlobUrlsFromContainers(bodyHost, styleHost).forEach((u) => {
      try {
        URL.revokeObjectURL(u);
      } catch (_) {}
    });
    hostEl.remove();
    throw err;
  }
}

async function renderSectionToPdfPages(pdf, sec, isFirstPdfPage) {
  const secRect = sec.getBoundingClientRect();
  const secWidthPx = Math.max(1, Math.round(secRect.width || 816));
  const secHeightPx = Math.max(1, Math.ceil(sec.scrollHeight || secRect.height || 1056));
  const ptPerPx = LETTER_WIDTH_PT / secWidthPx;
  const fullPagePx = Math.round(LETTER_HEIGHT_PT / ptPerPx);
  const linkRects = collectSectionLinkRects(sec, secRect);
  const slices = computeSafePageSlices(sec, secRect, fullPagePx);
  const effectiveScale =
    secHeightPx * PDF_RENDER_SCALE > MAX_CANVAS_HEIGHT_PX
      ? Math.max(1, MAX_CANVAS_HEIGHT_PX / secHeightPx)
      : PDF_RENDER_SCALE;

  const fullCanvas = await window.html2canvas(sec, {
    scale: effectiveScale,
    backgroundColor: "#ffffff",
    useCORS: true,
    logging: false,
    width: secWidthPx,
    height: secHeightPx,
    windowWidth: secWidthPx,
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

      sliceCanvas.width = Math.round(secWidthPx * effectiveScale);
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

      const imgDataUrl = sliceCanvas.toDataURL("image/jpeg", PDF_JPEG_QUALITY);
      const sliceHeightPt = Math.min(LETTER_HEIGHT_PT - slice.topPadPt, sliceHeightPx * ptPerPx);
      pdf.addImage(
        imgDataUrl,
        "JPEG",
        0,
        slice.topPadPt,
        LETTER_WIDTH_PT,
        sliceHeightPt,
        undefined,
        "FAST"
      );

      // Overlay clickable PDF hyperlink annotations for links on this page slice
      for (const lk of linkRects) {
        const midY = lk.yPx + lk.hPx / 2;
        if (midY >= slice.startY && midY <= slice.endY) {
          const xPt = lk.xPx * ptPerPx;
          const yPt = slice.topPadPt + (lk.yPx - slice.startY) * ptPerPx;
          const wPt = lk.wPx * ptPerPx;
          const hPt = lk.hPx * ptPerPx;
          pdf.link(xPt, yPt, wPt, hPt, { url: lk.url });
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
    for (const sec of targetSections) {
      isFirstPdfPage = await renderSectionToPdfPages(pdf, sec, isFirstPdfPage);
    }

    return new Uint8Array(pdf.output("arraybuffer"));
  } finally {
    collectBlobUrlsFromContainers(bodyHost, styleHost).forEach((u) => {
      try {
        URL.revokeObjectURL(u);
      } catch (_) {}
    });
    hostEl.remove();
  }
}
