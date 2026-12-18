/**
 * Default Spreadsheet & Updated Templates Auto-Load Test Suite
 *
 * Run with:
 *   node --test tests/default-uploads.test.js
 */

const test = require("node:test");
const assert = require("node:assert/strict");
const crypto = require("node:crypto");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const { DOMParser, XMLSerializer } = require("./xml-dom-shim.js");

const ROOT_DIR = path.resolve(__dirname, "..");

function createMockElement() {
  const classes = new Set();
  return {
    addEventListener: () => {},
    classList: {
      add: (...names) => names.forEach((n) => classes.add(n)),
      remove: (...names) => names.forEach((n) => classes.delete(n)),
      toggle: (name, force) => {
        if (force === undefined) {
          if (classes.has(name)) classes.delete(name);
          else classes.add(name);
        } else if (force) {
          classes.add(name);
        } else {
          classes.delete(name);
        }
      },
      contains: (name) => classes.has(name),
    },
    querySelectorAll: () => [],
    querySelector: () => null,
    replaceChildren: () => {},
    appendChild: () => {},
    childNodes: [],
    setAttribute: () => {},
    getAttribute: () => "",
    hasAttribute: () => false,
    closest: () => null,
    style: {},
    innerHTML: "",
    textContent: "",
    value: "",
    checked: false,
    disabled: false,
    options: [],
  };
}

function loadAppWithDefaults({ protocol = "file:", loadBundle = true, fetchImpl = null } = {}) {
  const XLSX = require(path.join(ROOT_DIR, "vendor/xlsx.full.min.js"));
  const JSZip = require(path.join(ROOT_DIR, "vendor/jszip.min.js"));

  const elementsById = new Map();
  const appendedHeadNodes = [];
  let existingCspMeta = null;

  function getEl(id) {
    if (!elementsById.has(id)) {
      elementsById.set(id, createMockElement());
    }
    return elementsById.get(id);
  }

  const windowObj = {
    XLSX,
    JSZip,
    docx: { renderAsync: async () => {} },
    location: { protocol },
  };

  const sandbox = {
    XLSX,
    JSZip,
    Buffer,
    DOMParser,
    XMLSerializer,
    URL: { createObjectURL: () => "blob:test", revokeObjectURL: () => {} },
    Blob,
    Uint8Array,
    Set,
    Map,
    Date,
    Math,
    Number,
    String,
    Object,
    Array,
    RegExp,
    Promise,
    console,
    Intl,
    unescape,
    encodeURIComponent,
    setTimeout,
    clearTimeout,
    fetch: fetchImpl,
    window: windowObj,
    document: {
      addEventListener: () => {},
      getElementById: (id) => getEl(id),
      querySelector: (sel) => {
        if (sel === 'meta[http-equiv="Content-Security-Policy"]') return existingCspMeta;
        return createMockElement();
      },
      querySelectorAll: () => [],
      createElement: (tag) => ({
        ...createMockElement(),
        tagName: tag.toUpperCase(),
        httpEquiv: "",
        content: "",
        src: "",
      }),
      head: {
        appendChild: (node) => {
          appendedHeadNodes.push(node);
          if (node && node.httpEquiv === "Content-Security-Policy") {
            existingCspMeta = node;
          }
        },
      },
    },
  };

  const modules = [
    "js/formatting.js",
    "js/excel-parser.js",
    "js/docx-merge.js",
    "js/docx-to-email.js",
    "js/state.js",
    "js/studio-ui.js",
    "js/outlook-queue.js",
    "js/default-manifest.js",
    ...(loadBundle ? ["js/default-bundle.js"] : []),
    "js/default-loader.js",
    "js/app.js",
  ];

  const combined = modules
    .map((relPath) => fs.readFileSync(path.join(ROOT_DIR, relPath), "utf8"))
    .join("\n;\n");

  vm.runInNewContext(
    `${combined}\n;this.state = state;this.windowObj = window;`,
    sandbox
  );

  return {
    app: sandbox,
    windowObj: sandbox.windowObj,
    appendedHeadNodes,
    getEl,
  };
}

function sha256(buf) {
  return crypto.createHash("sha256").update(buf).digest("hex");
}

test("1. Generated default-manifest.js and default-bundle.js match disk files with SHA-256 parity", () => {
  const { windowObj, app } = loadAppWithDefaults({ protocol: "file:", loadBundle: true });

  const manifest = windowObj.KHC_DEFAULT_MANIFEST;
  const bundle = windowObj.KHC_DEFAULT_BUNDLE;

  assert.ok(manifest, "KHC_DEFAULT_MANIFEST must exist");
  assert.ok(bundle, "KHC_DEFAULT_BUNDLE must exist");
  assert.equal(manifest.excel.name, "FY27 School Task Tracker - Amanda.xlsx");
  assert.equal(
    manifest.excel.path,
    "KHC Communication - Templates/FY27 School Task Tracker - Amanda.xlsx"
  );
  assert.equal(manifest.templates.length, 15, "Expected 6 School + 9 Secretary templates");

  const schoolCount = manifest.templates.filter((t) => t.category === "school").length;
  const secCount = manifest.templates.filter((t) => t.category === "secretary").length;
  assert.equal(schoolCount, 6);
  assert.equal(secCount, 9);

  // Verify Excel SHA-256 parity
  const diskExcelAbs = path.join(ROOT_DIR, ...manifest.excel.path.split("/"));
  const diskExcelBytes = fs.readFileSync(diskExcelAbs);
  const decodedExcelBuf = app.base64ToArrayBuffer(bundle.excel.base64);
  assert.equal(
    sha256(Buffer.from(decodedExcelBuf)),
    sha256(diskExcelBytes),
    "Bundle Excel SHA-256 mismatch"
  );

  // Verify every template SHA-256 parity
  assert.equal(bundle.templates.length, manifest.templates.length);
  for (let i = 0; i < manifest.templates.length; i++) {
    const mItem = manifest.templates[i];
    const bItem = bundle.templates[i];
    assert.equal(bItem.name, mItem.name);
    assert.equal(bItem.path, mItem.path);
    assert.equal(bItem.category, mItem.category);

    const diskAbs = path.join(ROOT_DIR, ...mItem.path.split("/"));
    const diskBytes = fs.readFileSync(diskAbs);
    const decodedBuf = app.base64ToArrayBuffer(bItem.base64);
    assert.equal(
      sha256(Buffer.from(decodedBuf)),
      sha256(diskBytes),
      `Bundle SHA-256 mismatch for ${mItem.path}`
    );
  }
});

test("2. encodeRelativeAssetPath, base64ToArrayBuffer, and HTTP/file loadDefaultAssetBuffer behavior", async () => {
  const encoded = loadAppWithDefaults({ protocol: "https:", loadBundle: false }).app.encodeRelativeAssetPath(
    "KHC Communication - Templates/Updated Templates/Templates/SCHOOL - Email 1 - Mth00.docx"
  );
  assert.equal(
    encoded,
    "KHC%20Communication%20-%20Templates/Updated%20Templates/Templates/SCHOOL%20-%20Email%201%20-%20Mth00.docx"
  );

  // Test HTTP fetch path
  const fetchedUrls = [];
  const sampleBytes = Uint8Array.from([1, 2, 3, 4, 5]);
  const httpCtx = loadAppWithDefaults({
    protocol: "https:",
    loadBundle: false,
    fetchImpl: async (url) => {
      fetchedUrls.push(url);
      return {
        ok: true,
        status: 200,
        arrayBuffer: async () => sampleBytes.buffer.slice(0),
      };
    },
  });
  const httpBuf = await httpCtx.app.loadDefaultAssetBuffer(
    httpCtx.windowObj.KHC_DEFAULT_MANIFEST.excel
  );
  assert.equal(fetchedUrls.length, 1);
  assert.equal(
    fetchedUrls[0],
    "KHC%20Communication%20-%20Templates/FY27%20School%20Task%20Tracker%20-%20Amanda.xlsx"
  );
  assert.deepEqual(Array.from(new Uint8Array(httpBuf)), [1, 2, 3, 4, 5]);

  // Test file:// missing bundle error
  const missingBundleCtx = loadAppWithDefaults({ protocol: "file:", loadBundle: false });
  await assert.rejects(
    () =>
      missingBundleCtx.app.loadDefaultAssetBuffer(
        missingBundleCtx.windowObj.KHC_DEFAULT_MANIFEST.excel
      ),
    /Offline default bundle not found/i
  );
});

test("3. End-to-end default Excel parsing and all 15 Updated Templates validation via file:// bundle", async () => {
  const { app } = loadAppWithDefaults({ protocol: "file:", loadBundle: true });

  await app.loadDefaultUploads();

  assert.equal(app.state.defaults.excelIsDefault, true);
  assert.equal(app.state.defaults.templatesAreDefault, true);
  assert.ok(app.state.schools.length > 0, "Expected parsed schools from default tracker");
  assert.equal(app.state.templates.size, 15, "Expected all 15 default templates registered");

  const loaded = Array.from(app.state.templates.values());
  assert.equal(loaded.filter((t) => t.category === "school").length, 6);
  assert.equal(loaded.filter((t) => t.category === "secretary").length, 9);

  for (const tmpl of loaded) {
    const cache = await app.getOrCreateTemplateCache(tmpl);
    assert.ok(
      cache.xmlEntries.some((e) => e.path.toLowerCase() === "word/document.xml"),
      `Missing word/document.xml in ${tmpl.name}`
    );
  }
});

test("4. installRuntimeCsp sets connect-src 'self' on HTTP(S) and 'none' on file://", () => {
  for (const protocol of ["http:", "https:"]) {
    const ctx = loadAppWithDefaults({ protocol, loadBundle: false });
    ctx.app.installRuntimeCsp();
    const cspMeta = ctx.appendedHeadNodes.find((n) => n.httpEquiv === "Content-Security-Policy");
    assert.ok(cspMeta, `CSP meta should be injected for ${protocol}`);
    assert.match(cspMeta.content, /script-src 'none'/);
    assert.match(cspMeta.content, /connect-src 'self'/);
  }

  const fileCtx = loadAppWithDefaults({ protocol: "file:", loadBundle: false });
  fileCtx.app.installRuntimeCsp();
  const fileCsp = fileCtx.appendedHeadNodes.find((n) => n.httpEquiv === "Content-Security-Policy");
  assert.ok(fileCsp);
  assert.match(fileCsp.content, /script-src 'none'/);
  assert.match(fileCsp.content, /connect-src 'none'/);
});

test("5. User-override guard prevents non-forced defaults from overwriting uploaded data", async () => {
  const { app } = loadAppWithDefaults({ protocol: "file:", loadBundle: true });

  const customRow = { "School Name": "Custom Uploaded Elementary", _selected: true };
  app.state.schools = [customRow];
  app.state.defaults.excelLoadedByUser = true;

  app.state.templates.set("custom::MyTemplate.docx", {
    id: "custom::MyTemplate.docx",
    name: "MyTemplate.docx",
    category: "extra",
    buf: new ArrayBuffer(0),
  });
  app.state.defaults.templatesLoadedByUser = true;

  const excelResult = await app.loadDefaultExcel({ force: false, syncStudio: false });
  const tmplResult = await app.loadDefaultTemplates({ force: false, syncStudio: false });

  assert.equal(excelResult, false);
  assert.equal(tmplResult, false);
  assert.equal(app.state.schools.length, 1);
  assert.equal(app.state.schools[0]["School Name"], "Custom Uploaded Elementary");
  assert.equal(app.state.templates.size, 1);
  assert.ok(app.state.templates.has("custom::MyTemplate.docx"));
});
