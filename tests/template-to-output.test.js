/**
 * Input-to-Output Comparison Test Suite for `KHC Communication - Templates`
 *
 * Run with:
 *   node --test tests/template-to-output.test.js
 *
 * Validates `KHC Communication - Templates` end-to-end by comparing:
 *   1. Input spreadsheet (`Comms Merge.xlsx`) + all input templates (`Templates/` & `Secretary Emails/`)
 *      directly against the saved output files in `Output/<School Name>/` (and `Secretary Emails/`).
 *   2. Freshly merged output from `app.js` against every saved `.docx` in `Output/` for 1:1 reproducibility.
 *   3. Live inline field overrides & reset behavior.
 */

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");
const vm = require("node:vm");

const { DOMParser, XMLSerializer } = require("./xml-dom-shim.js");

const ROOT_DIR = path.resolve(__dirname, "..");
const BUNDLE_DIR = path.join(ROOT_DIR, "KHC Communication - Templates");
const EXCEL_PATH = path.join(BUNDLE_DIR, "Comms Merge.xlsx");
const SCHOOL_TMPL_DIR = path.join(BUNDLE_DIR, "Templates");
const SECRETARY_TMPL_DIR = path.join(BUNDLE_DIR, "Secretary Emails");
const OUTPUT_DIR = path.join(BUNDLE_DIR, "Output");

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

function loadAppContext() {
  const XLSX = require(path.join(ROOT_DIR, "vendor/xlsx.full.min.js"));
  const JSZip = require(path.join(ROOT_DIR, "vendor/jszip.min.js"));

  const docxCtx = {
    JSZip,
    DOMParser,
    XMLSerializer,
    Node: { ELEMENT_NODE: 1, TEXT_NODE: 3, DOCUMENT_NODE: 9 },
    window: {},
  };
  docxCtx.globalThis = docxCtx;
  vm.runInNewContext(
    fs.readFileSync(path.join(ROOT_DIR, "vendor/docx-preview.min.js"), "utf8"),
    docxCtx
  );

  const mockElement = {
    addEventListener: () => {},
    classList: { add: () => {}, remove: () => {}, toggle: () => {} },
    querySelectorAll: () => [],
    replaceChildren: () => {},
    setAttribute: () => {},
    getAttribute: () => "",
    closest: () => mockElement,
    style: {},
  };

  const sandbox = {
    XLSX,
    JSZip,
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
    setTimeout,
    clearTimeout,
    window: { XLSX, JSZip, docx: docxCtx.docx },
    document: {
      addEventListener: () => {},
      getElementById: () => mockElement,
      querySelector: () => mockElement,
      querySelectorAll: () => [],
      createElement: () => mockElement,
    },
  };

  const appCode = fs.readFileSync(path.join(ROOT_DIR, "app.js"), "utf8");
  vm.runInNewContext(`${appCode}\n;this.state = state;`, sandbox);
  return { app: sandbox, XLSX, JSZip, docxPreview: docxCtx.docx };
}

function extractParagraphTexts(xmlString, app) {
  const doc = new DOMParser().parseFromString(xmlString, "application/xml");
  const paragraphs = doc.getElementsByTagNameNS(W_NS, "p");

  return paragraphs.map((p) => {
    let text = "";
    function collectRuns(container) {
      for (let child = container.firstChild; child; child = child.nextSibling) {
        if (child.nodeType !== 1 || child.namespaceURI !== W_NS) continue;
        if (child.localName === "r") {
          text += app.getRunText(child);
        } else if (
          child.localName === "hyperlink" ||
          child.localName === "smartTag" ||
          child.localName === "ins"
        ) {
          collectRuns(child);
        } else if (child.localName === "sdt") {
          const sdtContents = child.getElementsByTagNameNS(W_NS, "sdtContent");
          for (const sc of sdtContents) collectRuns(sc);
        }
      }
    }
    collectRuns(p);
    return text;
  });
}

function extractRelationships(relsXmlString) {
  const doc = new DOMParser().parseFromString(relsXmlString, "application/xml");
  return doc.getElementsByTagName("Relationship").map((rel) => ({
    id: rel.getAttribute("Id"),
    type: rel.getAttribute("Type") || "",
    target: rel.getAttribute("Target") || "",
  }));
}

function applyExpectedParagraphReplacements(tmplParagraphText, textMap) {
  let current = tmplParagraphText;
  for (const [key, value] of Object.entries(textMap)) {
    if (!key) continue;
    const keyLower = key.toLowerCase();
    let searchFrom = 0;

    while (true) {
      const matchStart = current.toLowerCase().indexOf(keyLower, searchFrom);
      if (matchStart === -1) break;
      const matchEnd = matchStart + key.length;

      let replacementValue = value;
      if (
        keyLower === "{{incentives}}" &&
        replacementValue &&
        current.slice(0, matchStart).trim() &&
        !current.slice(0, matchStart).endsWith("\n")
      ) {
        replacementValue = "\n" + replacementValue;
      }

      current = current.slice(0, matchStart) + replacementValue + current.slice(matchEnd);
      searchFrom = matchStart + replacementValue.length;
    }
  }
  return current;
}

function sha256(buf) {
  return crypto.createHash("sha256").update(buf).digest("hex");
}

function listDocxFilesInDir(dirPath) {
  if (!fs.existsSync(dirPath)) return [];
  return fs
    .readdirSync(dirPath, { withFileTypes: true })
    .filter((d) => d.isFile() && d.name.toLowerCase().endsWith(".docx") && !d.name.startsWith("~$"))
    .map((d) => d.name)
    .sort((a, b) => a.localeCompare(b));
}

function loadCurrentInputs(app) {
  app.parseExcelBuffer(fs.readFileSync(EXCEL_PATH), "Comms Merge.xlsx");
  assert.ok(app.state.schools.length > 0, "Expected at least one valid school row in Comms Merge.xlsx");

  for (const fileName of listDocxFilesInDir(SCHOOL_TMPL_DIR)) {
    const abs = path.join(SCHOOL_TMPL_DIR, fileName);
    app.registerTemplateBuffer(fileName, fs.readFileSync(abs), `Templates/${fileName}`, null);
  }

  for (const fileName of listDocxFilesInDir(SECRETARY_TMPL_DIR)) {
    const abs = path.join(SECRETARY_TMPL_DIR, fileName);
    app.registerTemplateBuffer(fileName, fs.readFileSync(abs), `Secretary Emails/${fileName}`, null);
  }

  const orderedTemplates = app.getOrderedTemplates({ includeDisabledGroups: false });
  return { schools: app.state.schools, templates: orderedTemplates };
}

test("1. Current KHC Communication - Templates inputs and Output directory structure match 1:1", () => {
  const { app } = loadAppContext();
  const { schools, templates } = loadCurrentInputs(app);

  const schoolTemplates = templates.filter((t) => t.category === "school");
  const secretaryTemplates = templates.filter((t) => t.category === "secretary");
  assert.equal(schoolTemplates.length, 6, "Expected 6 School Package templates in Templates/");
  assert.equal(secretaryTemplates.length, 8, "Expected 8 Secretary Email templates in Secretary Emails/");

  const usedFoldersLower = new Set();
  const expectedSchoolFolders = [];

  for (const row of schools) {
    const mergeInfo = app.buildReplacements(row);
    const folderName = app.allocateUniqueFolderName(mergeInfo.safeSchoolName, usedFoldersLower);
    expectedSchoolFolders.push(folderName);

    const schoolOutDir = path.join(OUTPUT_DIR, folderName);
    const secOutDir = path.join(schoolOutDir, "Secretary Emails");

    assert.ok(fs.existsSync(schoolOutDir), `Missing output school folder: ${schoolOutDir}`);
    assert.ok(fs.existsSync(secOutDir), `Missing Secretary Emails output subfolder: ${secOutDir}`);

    const expectedRootNames = [...schoolTemplates]
      .map((tmpl) => app.resolveOutputFileSpec(tmpl, row, mergeInfo, folderName).outputName)
      .sort((a, b) => a.localeCompare(b));

    const expectedSecNames = [...secretaryTemplates]
      .map((tmpl) => app.resolveOutputFileSpec(tmpl, row, mergeInfo, folderName).outputName)
      .sort((a, b) => a.localeCompare(b));

    const actualRootNames = listDocxFilesInDir(schoolOutDir);
    const actualSecNames = listDocxFilesInDir(secOutDir);

    assert.deepEqual(
      actualRootNames,
      expectedRootNames,
      `Root school package files in Output/${folderName} do not match expected filenames`
    );
    assert.deepEqual(
      actualSecNames,
      expectedSecNames,
      `Secretary Email files in Output/${folderName}/Secretary Emails do not match expected filenames`
    );
  }

  const actualOutputSubdirs = fs
    .readdirSync(OUTPUT_DIR, { withFileTypes: true })
    .filter((d) => d.isDirectory() && !d.name.startsWith("."))
    .map((d) => d.name)
    .sort((a, b) => a.localeCompare(b));

  assert.deepEqual(
    actualOutputSubdirs,
    expectedSchoolFolders.sort((a, b) => a.localeCompare(b)),
    "School folders in Output/ should match rows in Comms Merge.xlsx"
  );
});

test("2. Input Template ↔ Saved Output (.docx) comparison across all 14 files in Output/", async (t) => {
  const { app, JSZip, docxPreview } = loadAppContext();
  const { schools, templates } = loadCurrentInputs(app);
  const usedFoldersLower = new Set();

  for (const row of schools) {
    const mergeInfo = app.buildReplacements(row);
    const folderName = app.allocateUniqueFolderName(mergeInfo.safeSchoolName, usedFoldersLower);

    for (const tmpl of templates) {
      const spec = app.resolveOutputFileSpec(tmpl, row, mergeInfo, folderName);
      const savedOutputPath = path.join(OUTPUT_DIR, spec.fullRelPath);

      await t.test(`${tmpl.name} → ${spec.fullRelPath}`, async () => {
        assert.ok(fs.existsSync(savedOutputPath), `Expected output file missing: ${savedOutputPath}`);
        assert.ok(!spec.outputName.includes("SCHOOL"), `Unresolved SCHOOL token in ${spec.outputName}`);
        assert.ok(!spec.outputName.includes("TEMPLATE"), `Unresolved TEMPLATE token in ${spec.outputName}`);
        assert.ok(!spec.outputName.includes("Mth00"), `Unresolved Mth00 token in ${spec.outputName}`);
        assert.ok(!spec.outputName.includes("Mon00"), `Unresolved Mon00 token in ${spec.outputName}`);

        const savedOutBuf = fs.readFileSync(savedOutputPath);
        const freshOutBytes = await app.generateMergedDocx(tmpl.buf, mergeInfo, { previewFast: false });

        const tmplZip = await JSZip.loadAsync(tmpl.buf);
        const savedZip = await JSZip.loadAsync(savedOutBuf);
        const freshZip = await JSZip.loadAsync(freshOutBytes);

        // A) Compare Input Template XML → Saved Output XML (and Fresh Merge ↔ Saved Output)
        const xmlPaths = Object.keys(tmplZip.files).filter((p) =>
          /^word\/(document|header\d*|footer\d*)\.xml$/i.test(p)
        );

        for (const xmlPath of xmlPaths) {
          const tmplParas = extractParagraphTexts(await tmplZip.file(xmlPath).async("string"), app);
          const savedParas = extractParagraphTexts(await savedZip.file(xmlPath).async("string"), app);
          const freshParas = extractParagraphTexts(await freshZip.file(xmlPath).async("string"), app);

          assert.equal(
            savedParas.length,
            tmplParas.length,
            `Paragraph count changed between template and saved output in ${xmlPath}`
          );

          for (let i = 0; i < tmplParas.length; i++) {
            const rawTmplPara = tmplParas[i];
            const savedOutPara = savedParas[i];
            const hasTag = /\{\{[^}]+\}\}/.test(rawTmplPara);

            if (!hasTag) {
              assert.equal(
                savedOutPara,
                rawTmplPara,
                `Non-placeholder paragraph #${i} was altered in ${spec.fullRelPath}`
              );
            } else {
              const expectedPara = applyExpectedParagraphReplacements(rawTmplPara, mergeInfo.textMap);
              assert.equal(
                savedOutPara,
                expectedPara,
                `Merged placeholder paragraph #${i} mismatch in ${spec.fullRelPath}`
              );
              assert.ok(
                !/\{\{[^}]+\}\}/.test(savedOutPara),
                `Unreplaced {{...}} placeholder left in ${spec.fullRelPath}: ${savedOutPara}`
              );
            }
          }

          // Fresh merge from app.js must also match saved Output file 1:1
          assert.deepEqual(
            freshParas,
            savedParas,
            `Fresh merge paragraphs differ from saved output: ${spec.fullRelPath}`
          );
        }

        // B) Compare Input Template Hyperlinks (.rels) → Saved Output Hyperlinks (.rels)
        const relsPaths = Object.keys(tmplZip.files).filter((p) =>
          /^word\/_rels\/.*\.rels$/i.test(p)
        );

        for (const relPath of relsPaths) {
          const tmplRels = extractRelationships(await tmplZip.file(relPath).async("string"));
          const savedRels = extractRelationships(await savedZip.file(relPath).async("string"));
          const freshRels = extractRelationships(await freshZip.file(relPath).async("string"));

          assert.equal(savedRels.length, tmplRels.length, `Relationship count changed in ${relPath}`);

          for (let i = 0; i < tmplRels.length; i++) {
            const before = tmplRels[i];
            const after = savedRels[i];
            assert.equal(after.id, before.id);

            const normTarget = before.target.trim().replace(/\/+$/, "").toLowerCase();
            if (before.type.toLowerCase().includes("hyperlink") && normTarget === "https://replace-me") {
              assert.equal(
                after.target,
                mergeInfo.friendlyUrl,
                `Friendly URL hyperlink was not updated in ${spec.fullRelPath}`
              );
            } else if (
              before.type.toLowerCase().includes("hyperlink") &&
              normTarget === "https://replace-google-folder"
            ) {
              assert.equal(
                after.target,
                mergeInfo.driveLink,
                `Google Drive hyperlink was not updated in ${spec.fullRelPath}`
              );
            } else {
              assert.equal(
                after.target,
                before.target,
                `Static relationship ${before.id} was unexpectedly altered in ${spec.fullRelPath}`
              );
            }
          }

          assert.deepEqual(
            freshRels,
            savedRels,
            `Fresh merge hyperlinks differ from saved output: ${spec.fullRelPath}`
          );
        }

        // C) Verify embedded images (word/media/*) & fonts (word/fonts/*) match byte-for-byte
        const binaryAssets = Object.keys(tmplZip.files).filter(
          (p) => !tmplZip.files[p].dir && /^word\/(media|fonts)\//i.test(p)
        );
        for (const assetPath of binaryAssets) {
          const tmplHash = sha256(await tmplZip.file(assetPath).async("nodebuffer"));
          const savedHash = sha256(await savedZip.file(assetPath).async("nodebuffer"));
          assert.equal(savedHash, tmplHash, `Binary asset corrupted in saved output: ${assetPath}`);
        }

        // D) Verify live preview parser (docx-preview) parses the saved output cleanly
        const parsedDoc = await docxPreview.parseAsync(savedOutBuf);
        assert.ok(parsedDoc && parsedDoc.documentPart, `docx-preview failed to parse ${spec.fullRelPath}`);
      });
    }
  }
});

test("3. Live inline field override updates merged output vs saved baseline and resets cleanly", async () => {
  const { app, JSZip } = loadAppContext();
  const { schools, templates } = loadCurrentInputs(app);

  const schoolRow = schools[0];
  const origSchoolName = schoolRow["School Name"];
  const origCommsName = schoolRow["Comms Name"];

  const secTemplate = templates.find(
    (t) => t.category === "secretary" && t.name.includes("Save the Date")
  );
  assert.ok(secTemplate, "Expected Secretary 'Save the Date' template");

  // Simulate inline edits in the Live Preview Studio sidebar
  schoolRow["School Name"] = "Heartland Elementary";
  schoolRow["Comms Name"] = "Taylor Brooks";
  schoolRow["Incentives"] = "Custom Incentive Alpha\nCustom Incentive Beta";
  schoolRow["Friendly URL"] = "www2.heart.org/custom-heartland";
  schoolRow._modifiedCols.add("School Name");
  schoolRow._modifiedCols.add("Comms Name");
  schoolRow._modifiedCols.add("Incentives");
  schoolRow._modifiedCols.add("Friendly URL");

  const overriddenMerge = app.buildReplacements(schoolRow);
  const overriddenSpec = app.resolveOutputFileSpec(secTemplate, schoolRow, overriddenMerge);
  assert.equal(
    overriddenSpec.fullRelPath,
    "Heartland Elementary/Secretary Emails/3 Heartland Elementary - FY27 Save the Date.docx"
  );

  const overriddenBytes = await app.generateMergedDocx(secTemplate.buf, overriddenMerge, {
    previewFast: true,
  });
  const overriddenZip = await JSZip.loadAsync(overriddenBytes);
  const overriddenText = extractParagraphTexts(
    await overriddenZip.file("word/document.xml").async("string"),
    app
  ).join("\n");
  const overriddenRels = extractRelationships(
    await overriddenZip.file("word/_rels/document.xml.rels").async("string")
  );

  assert.ok(overriddenText.includes("Heartland Elementary KHC Email #1"));
  assert.ok(overriddenText.includes("Hello Taylor Brooks!"));
  assert.ok(overriddenText.includes("• Custom Incentive Alpha\n• Custom Incentive Beta"));
  assert.ok(overriddenRels.some((r) => r.target === "https://www2.heart.org/custom-heartland"));

  // Reset overrides and confirm exact baseline values from Comms Merge.xlsx are restored
  app.resetActiveSchoolOverrides();
  assert.equal(schoolRow._modifiedCols.size, 0);
  assert.equal(schoolRow["School Name"], origSchoolName);
  assert.equal(schoolRow["Comms Name"], origCommsName);
});

test("4. PDF export naming, smart page-break slicing, and clickable PDF link generation", () => {
  const { app } = loadAppContext();
  const { schools, templates } = loadCurrentInputs(app);
  const row = schools[0];
  const mergeInfo = app.buildReplacements(row);

  // Verify PDF output filenames & subfolder paths mirror .docx 1:1 across all 14 templates
  for (const tmpl of templates) {
    const spec = app.resolveOutputFileSpec(tmpl, row, mergeInfo);
    assert.ok(spec.pdfOutputName.endsWith(".pdf"));
    assert.equal(spec.pdfOutputName, spec.outputName.replace(/\.docx$/i, ".pdf"));
    if (tmpl.category === "secretary") {
      assert.ok(spec.pdfFullRelPath.includes("/Secretary Emails/"));
    }
  }

  // Verify smart page-break slicer snaps above straddling text lines/images instead of cutting them
  const mockSec = {
    scrollHeight: 2100,
    querySelectorAll: () => [
      {
        // Straddles default Page 1 cut (~997px) from 985px..1015px
        getClientRects: () => [{ top: 985, bottom: 1015, width: 400, height: 30 }],
      },
    ],
  };
  const slices = app.computeSafePageSlices(mockSec, { top: 0, height: 2100 }, 1056);
  assert.ok(slices.length >= 2, "Expected multi-page slices for 2100px tall document");
  assert.ok(slices[0].endY <= 985, `Expected slice 0 to snap above straddling line, got ${slices[0].endY}`);

  // Verify bundled jsPDF produces valid PDF bytes with clickable hyperlink annotations
  const { jsPDF } = require(path.join(ROOT_DIR, "vendor/jspdf.umd.min.js"));
  const pdf = new jsPDF({ orientation: "portrait", unit: "pt", format: "letter", compress: false });
  pdf.text("American Heart Elementary", 72, 72);
  pdf.link(72, 60, 180, 20, { url: mergeInfo.friendlyUrl });
  const pdfBytes = Buffer.from(pdf.output("arraybuffer"));
  const pdfAscii = pdfBytes.toString("latin1");

  assert.ok(pdfAscii.startsWith("%PDF-"), "Expected valid %PDF header");
  assert.ok(pdfAscii.includes(mergeInfo.friendlyUrl), "Expected clickable Friendly URL annotation in PDF");
});
