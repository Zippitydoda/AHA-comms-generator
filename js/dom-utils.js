/* KHC Communication Merge Studio — Shared DOM, Status Banner & File-System Utilities */

const STATUS_BANNER_CLASSES = ["status-ok", "status-warn", "status-err", "status-info"];

function setStatusBanner(targetId, kind, message = "") {
  const el = document.getElementById(targetId);
  if (!el) return;
  el.classList.remove(...STATUS_BANNER_CLASSES);
  if (!kind || kind === "clear" || !message) {
    el.classList.add("hidden");
    el.textContent = "";
    return;
  }
  el.classList.remove("hidden");
  el.classList.add(`status-${kind}`);
  el.textContent = message;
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
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

async function writeFileToDirectoryHandle(dirHandle, fileName, data) {
  const fileHandle = await dirHandle.getFileHandle(fileName, { create: true });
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
      container.querySelectorAll("[src], image").forEach((el) => {
        const src =
          el.getAttribute("src") ||
          el.getAttribute("href") ||
          el.getAttribute("xlink:href") ||
          "";
        if (src.startsWith("blob:")) urls.add(src);
      });
    }
    const text = container.textContent || "";
    const matches = text.matchAll(/blob:[^)"'\s]+/g);
    for (const m of matches) {
      urls.add(m[0]);
    }
  }
  return Array.from(urls);
}
