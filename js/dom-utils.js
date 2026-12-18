/* KHC Communication Merge Studio — Shared DOM, Status Banner & File-System Utilities */

const STATUS_BANNER_CLASSES = ["status-ok", "status-warn", "status-err", "status-info"];

function setStatusBanner(targetId, kind, message = "") {
  const bannerElement = document.getElementById(targetId);
  if (!bannerElement) return;
  bannerElement.classList.remove(...STATUS_BANNER_CLASSES);
  if (!kind || kind === "clear" || !message) {
    bannerElement.classList.add("hidden");
    bannerElement.textContent = "";
    return;
  }
  bannerElement.classList.remove("hidden");
  bannerElement.classList.add(`status-${kind}`);
  bannerElement.textContent = message;
}

function showUploadError(message, targetId = "excelStatus") {
  setStatusBanner(targetId, "err", message);
}

function showUploadInfo(message, targetId = "excelStatus") {
  setStatusBanner(targetId, "info", message);
}

function clearUploadStatus(targetId) {
  setStatusBanner(targetId, "clear", "");
}

function triggerBlobDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const downloadLink = document.createElement("a");
  downloadLink.href = url;
  downloadLink.download = filename;
  document.body.appendChild(downloadLink);
  downloadLink.click();
  downloadLink.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

async function writeFileToDirectoryHandle(directoryHandle, fileName, data) {
  const fileHandle = await directoryHandle.getFileHandle(fileName, { create: true });
  const writable = await fileHandle.createWritable();
  try {
    await writable.write(data);
    await writable.close();
  } catch (err) {
    if (typeof writable.abort === "function") {
      await writable.abort().catch(() => {});
    }
    throw err;
  }
}

function collectBlobUrlsFromContainers(...containers) {
  const urls = new Set();
  for (const container of containers) {
    if (!container) continue;
    if (typeof container.querySelectorAll === "function") {
      container.querySelectorAll("[src], image").forEach((mediaElement) => {
        const sourceUrl =
          mediaElement.getAttribute("src") ||
          mediaElement.getAttribute("href") ||
          mediaElement.getAttribute("xlink:href") ||
          "";
        if (sourceUrl.startsWith("blob:")) urls.add(sourceUrl);
      });
    }
    const text = container.textContent || "";
    const matches = text.matchAll(/blob:[^)"'\s]+/g);
    for (const blobMatch of matches) {
      urls.add(blobMatch[0]);
    }
  }
  return Array.from(urls);
}
