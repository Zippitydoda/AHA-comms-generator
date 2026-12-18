/* KHC Communication Merge Studio — Hybrid Default Asset Loader (HTTP fetch + file:// bundle) */

function isFileProtocol() {
  return (
    typeof window !== "undefined" &&
    Boolean(window.location) &&
    window.location.protocol === "file:"
  );
}

function encodeRelativeAssetPath(relativePath) {
  return String(relativePath || "")
    .replace(/\\/g, "/")
    .split("/")
    .filter((pathSegment) => pathSegment.length > 0)
    .map((pathSegment) => encodeURIComponent(pathSegment))
    .join("/");
}

function base64ToArrayBuffer(base64) {
  const cleanBase64 = String(base64 || "");
  if (typeof atob === "function") {
    const binary = atob(cleanBase64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    return bytes.buffer;
  }
  if (typeof Buffer !== "undefined") {
    const nodeBuffer = Buffer.from(cleanBase64, "base64");
    const bytes = new Uint8Array(nodeBuffer.byteLength);
    bytes.set(nodeBuffer);
    return bytes.buffer;
  }
  throw new Error("Base64 decoding is unavailable in this environment.");
}

function getDefaultManifest() {
  if (typeof window === "undefined") return null;
  const manifest = window.KHC_DEFAULT_MANIFEST;
  if (!manifest || !Array.isArray(manifest.templates)) {
    return null;
  }
  return manifest;
}

function findBundleEntryForAsset(assetItem) {
  if (typeof window === "undefined" || !window.KHC_DEFAULT_BUNDLE || !assetItem) {
    return null;
  }
  const bundle = window.KHC_DEFAULT_BUNDLE;
  const candidates = Array.isArray(bundle.templates) ? bundle.templates : [];

  return (
    candidates.find((entry) => assetItem.path && entry.path === assetItem.path) ||
    candidates.find((entry) => assetItem.name && entry.name === assetItem.name) ||
    null
  );
}

function ensureFileProtocolDefaultBundle(scriptSource = "js/default-bundle.js") {
  if (typeof window !== "undefined" && window.KHC_DEFAULT_BUNDLE) {
    return Promise.resolve(true);
  }
  if (!isFileProtocol()) {
    return Promise.resolve(false);
  }
  if (typeof document === "undefined" || typeof document.createElement !== "function") {
    return Promise.resolve(false);
  }

  const host = document.head || document.body;
  if (!host || typeof host.appendChild !== "function") {
    return Promise.resolve(false);
  }

  return new Promise((resolve) => {
    const script = document.createElement("script");
    script.src = scriptSource;
    script.async = false;
    script.onload = () => {
      resolve(Boolean(typeof window !== "undefined" && window.KHC_DEFAULT_BUNDLE));
    };
    script.onerror = () => {
      resolve(false);
    };
    host.appendChild(script);
  });
}

async function loadDefaultAssetBuffer(assetItem) {
  if (!assetItem || (!assetItem.path && !assetItem.name)) {
    throw new Error("Invalid default asset descriptor.");
  }

  if (!isFileProtocol()) {
    const encodedPath = encodeRelativeAssetPath(assetItem.path || assetItem.name);
    let fetchError = null;
    if (typeof fetch === "function") {
      try {
        const response = await fetch(encodedPath, { cache: "no-cache" });
        if (response && response.ok) {
          return await response.arrayBuffer();
        }
        fetchError = new Error(
          `HTTP ${response ? response.status : "error"} while loading "${assetItem.name || encodedPath}"`
        );
      } catch (err) {
        fetchError = err;
      }
    }

    const fallbackEntry = findBundleEntryForAsset(assetItem);
    if (fallbackEntry && fallbackEntry.base64) {
      return base64ToArrayBuffer(fallbackEntry.base64);
    }

    throw fetchError || new Error(`Could not fetch default file "${assetItem.path || assetItem.name}".`);
  }

  const bundleEntry = findBundleEntryForAsset(assetItem);
  if (bundleEntry && bundleEntry.base64) {
    return base64ToArrayBuffer(bundleEntry.base64);
  }

  throw new Error(
    'Offline default bundle not found. Run "node scripts/build-defaults.js" or upload files manually.'
  );
}
