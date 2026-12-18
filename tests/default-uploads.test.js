/**
 * Default Updated Templates Auto-Load Test Suite
 *
 * Run with:
 *   node --test tests/default-uploads.test.js
 */

const test = require("node:test");
const assert = require("node:assert/strict");
const crypto = require("node:crypto");
const fs = require("node:fs");
const path = require("node:path");

const { ROOT_DIR, getCanonicalAppScripts, loadStudioContext } = require("./test-harness.js");

function loadAppWithDefaults({ protocol = "file:", loadBundle = true, fetchImpl = null } = {}) {
  return loadStudioContext({
    protocol,
    loadDefaultBundle: loadBundle,
    fetchImpl,
  });
}

function sha256(buf) {
  return crypto.createHash("sha256").update(buf).digest("hex");
}

test("1. Generated default-manifest.js and default-bundle.js contain only Updated Templates with SHA-256 parity", () => {
  const { windowObj, app } = loadAppWithDefaults({ protocol: "file:", loadBundle: true });

  const manifest = windowObj.KHC_DEFAULT_MANIFEST;
  const bundle = windowObj.KHC_DEFAULT_BUNDLE;

  assert.ok(manifest, "KHC_DEFAULT_MANIFEST must exist");
  assert.ok(bundle, "KHC_DEFAULT_BUNDLE must exist");
  assert.equal(manifest.excel, undefined, "Manifest must not include a default Excel file");
  assert.equal(bundle.excel, undefined, "Bundle must not include a default Excel file");
  assert.equal(manifest.templates.length, 15, "Expected 6 School + 9 Secretary templates");

  const schoolCount = manifest.templates.filter((t) => t.category === "school").length;
  const secCount = manifest.templates.filter((t) => t.category === "secretary").length;
  assert.equal(schoolCount, 6);
  assert.equal(secCount, 9);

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

  // Test HTTP fetch path against a default template descriptor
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
  const firstTemplate = httpCtx.windowObj.KHC_DEFAULT_MANIFEST.templates[0];
  const httpBuf = await httpCtx.app.loadDefaultAssetBuffer(firstTemplate);
  assert.equal(fetchedUrls.length, 1);
  assert.equal(fetchedUrls[0], httpCtx.app.encodeRelativeAssetPath(firstTemplate.path));
  assert.deepEqual(Array.from(new Uint8Array(httpBuf)), [1, 2, 3, 4, 5]);

  // Test file:// missing bundle error
  const missingBundleCtx = loadAppWithDefaults({ protocol: "file:", loadBundle: false });
  await assert.rejects(
    () =>
      missingBundleCtx.app.loadDefaultAssetBuffer(
        missingBundleCtx.windowObj.KHC_DEFAULT_MANIFEST.templates[0]
      ),
    /Offline default bundle not found/i
  );
});

test("3. loadDefaultUploads loads all 15 Updated Templates and leaves Step 1 schools empty", async () => {
  const { app } = loadAppWithDefaults({ protocol: "file:", loadBundle: true });

  await app.loadDefaultUploads();

  assert.equal(app.state.schools.length, 0, "Step 1 spreadsheet must stay empty by default");
  assert.equal(app.state.defaults.templatesAreDefault, true);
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

test("5. User-override guard prevents non-forced defaults from overwriting uploaded templates", async () => {
  const { app } = loadAppWithDefaults({ protocol: "file:", loadBundle: true });

  app.state.templates.set("custom::MyTemplate.docx", {
    id: "custom::MyTemplate.docx",
    name: "MyTemplate.docx",
    category: "extra",
    buf: new ArrayBuffer(0),
  });
  app.state.defaults.templatesLoadedByUser = true;

  const tmplResult = await app.loadDefaultTemplates({ force: false, syncStudio: false });

  assert.equal(tmplResult, false);
  assert.equal(app.state.templates.size, 1);
  assert.ok(app.state.templates.has("custom::MyTemplate.docx"));
});

test("6. Canonical script DAG order and single-source template rule consistency", () => {
  const scripts = getCanonicalAppScripts();
  assert.deepEqual(scripts, [
    "js/formatting.js",
    "js/dom-utils.js",
    "js/excel-parser.js",
    "js/docx-merge.js",
    "js/docx-to-email.js",
    "js/pdf-export.js",
    "js/state.js",
    "js/default-manifest.js",
    "js/default-loader.js",
    "js/tables-ui.js",
    "js/studio-ui.js",
    "js/outlook-queue.js",
    "js/school-picker.js",
    "js/ingestion.js",
    "js/batch-export.js",
    "js/app.js",
  ]);

  const { app } = loadAppWithDefaults({ protocol: "file:", loadBundle: false });

  // Single-source-of-truth: every expected template resolves identically across inferDateColumnForTemplate and resolveTemplateRule
  const allExpected = [...app.EXPECTED_SCHOOL_TEMPLATES, ...app.EXPECTED_SECRETARY_TEMPLATES];
  for (const exp of allExpected) {
    const rule = app.resolveTemplateRule(exp.name);
    assert.equal(app.inferDateColumnForTemplate(exp.name), rule.dateCol);
    assert.equal(rule.dateCol, exp.dateCol || null);
    assert.equal(rule.fallbackDateCol, exp.fallbackDateCol || null);
    assert.equal(rule.role, exp.defaultRecipientRole || "comms");
  }

  // Slots 7 & 8 align with Updated Templates/ numbering
  assert.equal(app.EXPECTED_SECRETARY_TEMPLATES[7].name, "7 TEMPLATE - FY27 Last Chance.docx");
  assert.equal(
    app.EXPECTED_SECRETARY_TEMPLATES[8].name,
    "8 TEMPLATE - FY27 Final Social Media Reminder.docx"
  );
});
