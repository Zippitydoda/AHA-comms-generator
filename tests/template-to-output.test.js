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
const EXCEL_PATH = fs.existsSync(path.join(BUNDLE_DIR, "Comms Merge.xlsx"))
  ? path.join(BUNDLE_DIR, "Comms Merge.xlsx")
  : path.join(BUNDLE_DIR, "FY27 School Task Tracker - Amanda.xlsx");
const SCHOOL_TMPL_DIR = fs.existsSync(path.join(BUNDLE_DIR, "Templates"))
  ? path.join(BUNDLE_DIR, "Templates")
  : path.join(BUNDLE_DIR, "Updated Templates", "Templates");
const SECRETARY_TMPL_DIR = fs.existsSync(path.join(BUNDLE_DIR, "Secretary Emails"))
  ? path.join(BUNDLE_DIR, "Secretary Emails")
  : path.join(BUNDLE_DIR, "Updated Templates", "Secretary Emails");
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
    Intl,
    TextEncoder,
    unescape,
    encodeURIComponent,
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

  const jsModules = [
    "js/formatting.js",
    "js/excel-parser.js",
    "js/docx-merge.js",
    "js/docx-to-email.js",
    "js/pdf-export.js",
    "js/state.js",
    "js/studio-ui.js",
    "js/outlook-queue.js",
    "js/app.js",
  ];
  const combinedAppCode = jsModules
    .map((relPath) => fs.readFileSync(path.join(ROOT_DIR, relPath), "utf8"))
    .join("\n;\n");
  vm.runInNewContext(`${combinedAppCode}\n;this.state = state;`, sandbox);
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

function hasSavedOutputFixtures(dirPath) {
  if (!fs.existsSync(dirPath)) return false;
  return fs
    .readdirSync(dirPath, { withFileTypes: true })
    .some((d) => d.isDirectory() && !d.name.startsWith("."));
}

test("1. Current KHC Communication - Templates inputs and Output directory structure match 1:1", (t) => {
  if (!hasSavedOutputFixtures(OUTPUT_DIR)) {
    t.skip("Output/ reference directory has no saved school folders on disk");
    return;
  }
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
  if (!hasSavedOutputFixtures(OUTPUT_DIR)) {
    t.skip("Output/ reference directory has no saved school folders on disk");
    return;
  }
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
  const expectedSecName = secTemplate.name.replace("TEMPLATE", "Heartland Elementary");
  assert.equal(
    overriddenSpec.fullRelPath,
    `Heartland Elementary/Secretary Emails/${expectedSecName}`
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

test("5. Dynamic Excel merge fields: flexible matching, auto date detection, unmatched tags, and template analysis", async () => {
  const { app, XLSX, JSZip } = loadAppContext();

  // Build an in-memory Excel workbook with core + custom columns (text, number, formatted date, blank)
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    [
      "School Name",
      "Principal Name",
      "Fundraising Goal",
      "Assembly Day",
      "Kickoff Celebration Date",
      "Blank Extra",
    ],
    [
      "Lincoln Elementary",
      "Dr. Rivera",
      5000,
      46391, // Excel serial for 2027-01-04 (formatted as Excel date below)
      46412, // Excel serial for 2027-01-25 (detected via "Date" in header)
      "",
    ],
  ]);
  // Apply an explicit Excel date number format to "Assembly Day" (cell D2) even though header lacks "Date"
  ws["D2"].t = "n";
  ws["D2"].z = "m/d/yyyy";

  XLSX.utils.book_append_sheet(wb, ws, "Comms Mail Merge");
  const excelBuf = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
  app.parseExcelBuffer(excelBuf, "Custom Merge.xlsx");

  assert.equal(app.state.schools.length, 1);
  assert.ok(app.state.excelDateColumns.has("Assembly Day"), "Expected Excel date format to be auto-detected");
  assert.ok(app.state.excelDateColumns.has("Kickoff Celebration Date"), "Expected 'Date' header to be detected");
  assert.ok(!app.state.excelDateColumns.has("Fundraising Goal"), "Plain numeric column must not be treated as a date");

  // Build a minimal .docx with flexible placeholder formats, split runs, blank match, and an unmatched tag
  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>School: {{SchoolName}} | Principal: {{Principal Name}} / {{principal_name}} / {{PRINCIPAL-NAME}}</w:t></w:r></w:p>
    <w:p><w:r><w:t>Split run: {{Principal</w:t></w:r><w:r><w:t> Name}}</w:t></w:r></w:p>
    <w:p><w:r><w:t>Goal: \${{FundraisingGoal}} | Assembly: {{AssemblyDay}} | Celebration: {{Kickoff_Celebration_Date}}</w:t></w:r></w:p>
    <w:p><w:r><w:t>Blank: [{{BlankExtra}}] | Unmatched: {{TypoField}}</w:t></w:r></w:p>
  </w:body>
</w:document>`;

  const tmplZip = new JSZip();
  tmplZip.file("word/document.xml", docXml);
  const tmplBuf = await tmplZip.generateAsync({ type: "uint8array" });

  // Verify placeholder extraction catches split-run placeholders and preserves order
  const placeholders = await app.extractPlaceholdersFromDocx(tmplBuf);
  assert.ok(placeholders.includes("{{SchoolName}}"));
  assert.ok(placeholders.includes("{{Principal Name}}"));
  assert.ok(placeholders.includes("{{principal_name}}"));
  assert.ok(placeholders.includes("{{PRINCIPAL-NAME}}"));
  assert.ok(placeholders.includes("{{FundraisingGoal}}"));
  assert.ok(placeholders.includes("{{AssemblyDay}}"));
  assert.ok(placeholders.includes("{{Kickoff_Celebration_Date}}"));
  assert.ok(placeholders.includes("{{BlankExtra}}"));
  assert.ok(placeholders.includes("{{TypoField}}"));

  // Verify analyzeTemplateMergeFields classifies core, extra, date, and unmatched fields
  const row = app.state.schools[0];
  const analysis = app.analyzeTemplateMergeFields(placeholders, row, app.state.excelColumns);
  assert.equal(analysis.unmatched.length, 1);
  assert.equal(analysis.unmatched[0].token, "{{TypoField}}");

  const principalMatch = analysis.matched.find((m) => m.token === "{{Principal Name}}");
  assert.equal(principalMatch.col, "Principal Name");
  assert.equal(principalMatch.isExtra, true);
  assert.equal(principalMatch.isDate, false);

  const assemblyMatch = analysis.matched.find((m) => m.token === "{{AssemblyDay}}");
  assert.equal(assemblyMatch.col, "Assembly Day");
  assert.equal(assemblyMatch.isExtra, true);
  assert.equal(assemblyMatch.isDate, true);

  const schoolMatch = analysis.matched.find((m) => m.token === "{{SchoolName}}");
  assert.equal(schoolMatch.isExtra, false);

  // Verify full .docx merge output
  const mergeInfo = app.buildReplacements(row);
  const outBytes = await app.generateMergedDocx(tmplBuf, mergeInfo, { previewFast: false });
  const outZip = await JSZip.loadAsync(outBytes);
  const outParas = extractParagraphTexts(
    await outZip.file("word/document.xml").async("string"),
    app
  );

  assert.equal(
    outParas[0],
    "School: Lincoln Elementary | Principal: Dr. Rivera / Dr. Rivera / Dr. Rivera"
  );
  assert.equal(outParas[1], "Split run: Dr. Rivera");
  assert.equal(
    outParas[2],
    "Goal: $5000 | Assembly: Jan 04 | Celebration: Jan 25"
  );
  assert.equal(outParas[3], "Blank: [] | Unmatched: {{TypoField}}");
});

test("6. Multi-sheet tracker workbook: selects Comms tab, skips Row 1 banner, maps headers, and cleans formula-blank 0/1899 values", async () => {
  const { app, XLSX, JSZip } = loadAppContext();

  const wb = XLSX.utils.book_new();

  // Hidden Sheet 1 (School_Info X) — must be ignored
  const hiddenWs = XLSX.utils.aoa_to_sheet([
    ["School", "City"],
    ["Wrong Sheet School", "Nowhere"],
  ]);
  XLSX.utils.book_append_sheet(wb, hiddenWs, "School_Info X");
  wb.Workbook = { Sheets: [{ name: "School_Info X", Hidden: 1 }] };

  // Sheet 2: Comms (with Row 1 section banner, Row 2 headers with newlines/double spaces, and formula-blank 0 / 1899 dates)
  const commsWs = XLSX.utils.aoa_to_sheet([
    ["ALL SCHOOL COMMUNICATION", "COMMUNICATION PLAN", "", "", "", "", "INDIVIDUAL ALL SCHOOL COMMUNICATION"],
    [
      "School Name",
      "Preferred Comms Format",
      "Date:  Comms Plan",
      "Date:  Staff",
      "Date:  Save the Date",
      "Date:  Kickoff Day",
      "Date:  \nMid \nEvent",
      "Date:  \nLast Chance",
      "Date:  Thanks & Social Media",
      "Kickoff Date",
      "Donations Due",
      "Teacher STD",
      "Teacher MidEvent",
      "Teacher Last Chance",
      "Volunteer Name",
      "Volunteer Email Address",
      "Comms Name",
      "Comms Email Address",
      "Target Gift Cards",
      "Friendly URL",
      "Grab Bags",
      "Incentives",
      "Google Drive Comms Folder Link",
    ],
    [
      "Ada Deer Elementary",
      "Google Doc",
      46363, // Dec 07
      46370, // Dec 14
      46370, // Dec 14
      46391, // Jan 04
      46400, // Jan 13
      46407, // Jan 20
      46409, // Jan 22
      46391, // Jan 04
      46412, // Jan 25
      46371, // Dec 15
      46401, // Jan 14
      46409, // Jan 22
      "Tammy",
      "tlgrady@madison.k12.wi.us",
      "Stephanie",
      "smthurow@madison.k12.wi.us",
      "Earn up to $50 in Target gift cards!",
      "http://www2.heart.org/site/TR?fr_id=13401&pg=company&company_id=574684",
      "Complete KHC before kickoff for a grab bag!",
      "Raise $100 to win a warmie!\nTop fundraiser names the gym!",
      "https://drive.google.com/drive/folders/ada-deer",
    ],
    [
      "Hawthorne Elementary",
      "Google Doc",
      46475,
      46482,
      46482,
      46489,
      null,
      null,
      null,
      46489,
      46503,
      46483,
      1, // 12/31/1899 formula artifact (=S4+1 where S4 is blank)
      0, // 12/30/1899 formula artifact (=W4 where W4 is blank)
      "Antonio",
      "jcruzrodrigu@madison.k12.wi.us",
      0, // formula-blank Comms Name
      0, // formula-blank Comms Email
      "",
      0, // formula-blank Friendly URL
      "",
      0, // formula-blank Incentives
      "",
    ],
  ]);
  // Mark date formats on Comms date cells
  ["C3", "D3", "E3", "F3", "G3", "H3", "I3", "J3", "K3", "L3", "M3", "N3", "M4", "N4"].forEach((addr) => {
    if (commsWs[addr]) commsWs[addr].z = "m/d/yyyy";
  });
  // Mark formula-blank cells with formulas
  commsWs["M4"].f = "G4+1";
  commsWs["N4"].f = "I4";
  commsWs["Q4"].f = "School_Info!W26";
  commsWs["R4"].f = "School_Info!X26";
  commsWs["T4"].f = "School_Info!F26";
  commsWs["V4"].f = "Event_Details!N26";

  XLSX.utils.book_append_sheet(wb, commsWs, "Comms");
  wb.Workbook.Sheets.push({ name: "Comms", Hidden: 0 });

  // Sheet 3: Comms Mail Merge (must NOT be selected when Comms tab exists)
  const legacyWs = XLSX.utils.aoa_to_sheet([
    ["School Name"],
    ["Legacy Tab School"],
  ]);
  XLSX.utils.book_append_sheet(wb, legacyWs, "Comms Mail Merge");
  wb.Workbook.Sheets.push({ name: "Comms Mail Merge", Hidden: 0 });

  const buf = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
  app.parseExcelBuffer(buf, "FY27 KHC Tracker.xlsx");

  assert.equal(app.state.schools.length, 2, "Expected 2 schools from Comms tab");
  assert.equal(app.state.schools[0]["School Name"], "Ada Deer Elementary");
  assert.equal(app.state.schools[1]["School Name"], "Hawthorne Elementary");

  // Verify core + extra Comms merge fields on Ada Deer Elementary
  const adaInfo = app.buildReplacements(app.state.schools[0]);
  assert.equal(adaInfo.textMap["{{SchoolName}}"], "Ada Deer Elementary");
  assert.equal(adaInfo.textMap["{{CommsName}}"], "Stephanie");
  assert.equal(adaInfo.textMap["{{VolunteerName}}"], "Tammy");
  assert.equal(adaInfo.textMap["{{SaveTheDate}}"], "Dec 14");
  assert.equal(adaInfo.textMap["{{KickoffDate}}"], "Jan 04");
  assert.equal(adaInfo.textMap["{{MidEvent}}"], "Jan 13");
  assert.equal(adaInfo.textMap["{{LastChance}}"], "Jan 20");
  assert.equal(adaInfo.textMap["{{DonationsDueDate}}"], "Jan 25");
  assert.equal(adaInfo.textMap["{{SaveTheDateDate}}"], "Dec 15");
  assert.equal(adaInfo.textMap["{{MidEventDate}}"], "Jan 14");
  assert.equal(adaInfo.textMap["{{LastChanceTeacherDate}}"], "Jan 22");
  assert.equal(adaInfo.driveLink, "https://drive.google.com/drive/folders/ada-deer");
  assert.equal(adaInfo.normalizedMap["targetgiftcards"].value, "Earn up to $50 in Target gift cards!");
  assert.equal(adaInfo.normalizedMap["grabbags"].value, "Complete KHC before kickoff for a grab bag!");

  // Verify Hawthorne Elementary formula-blank 0s and 12/30/1899 / 12/31/1899 dates become empty strings
  const hawthorneInfo = app.buildReplacements(app.state.schools[1]);
  assert.equal(hawthorneInfo.textMap["{{CommsName}}"], "");
  assert.equal(hawthorneInfo.textMap["{{CommsEmail}}"], "");
  assert.equal(hawthorneInfo.textMap["{{FriendlyURL}}"], "");
  assert.equal(hawthorneInfo.textMap["{{Incentives}}"], "");
  assert.equal(hawthorneInfo.textMap["{{MidEventDate}}"], "");
  assert.equal(hawthorneInfo.textMap["{{LastChanceTeacherDate}}"], "");

  // Verify template merging populates Comms-specific fields like {{TargetGiftCards}}, {{GiftCards}}, {{GrabBags}}, and {{DonationsDue}}
  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>{{SchoolName}} | Due: {{DonationsDue}} | Gift Cards: {{GiftCards}} | Bags: {{GrabBags}}</w:t></w:r></w:p>
  </w:body>
</w:document>`;
  const tmplZip = new JSZip();
  tmplZip.file("word/document.xml", docXml);
  const tmplBuf = await tmplZip.generateAsync({ type: "uint8array" });

  const mergedBytes = await app.generateMergedDocx(tmplBuf, adaInfo, { previewFast: false });
  const mergedZip = await JSZip.loadAsync(mergedBytes);
  const paras = extractParagraphTexts(await mergedZip.file("word/document.xml").async("string"), app);
  assert.equal(
    paras[0],
    "Ada Deer Elementary | Due: Jan 25 | Gift Cards: Earn up to $50 in Target gift cards! | Bags: Complete KHC before kickoff for a grab bag!"
  );

  // Verify updated 9-file Secretary Emails list classification & ordering
  const newSecretaryFiles = [
    "8 TEMPLATE - FY27 Last Chance.docx",
    "1 TEMPLATE - FY27 Communication Plan.docx",
    "3 TEMPLATE - School Led Kickoff Reminder.docx",
    "3 TEMPLATE - AHA Led Kickoff Reminder.docx",
    "2 TEMPLATE - FY27 Staff.docx",
    "4 TEMPLATE - FY27 Save the Date.docx",
    "5 TEMPLATE - FY27 Kickoff.docx",
    "6 TEMPLATE - FY27 Mid Event.docx",
    "7 TEMPLATE - FY27 Final Social Media Reminder.docx",
  ];
  for (const name of newSecretaryFiles) {
    app.registerTemplateBuffer(name, tmplBuf, name, null);
  }
  const orderedSec = app.getOrderedTemplates({ includeDisabledGroups: false }).filter((t) => t.category === "secretary");
  assert.deepEqual(
    Array.from(orderedSec, (t) => t.name),
    [
      "1 TEMPLATE - FY27 Communication Plan.docx",
      "2 TEMPLATE - FY27 Staff.docx",
      "3 TEMPLATE - AHA Led Kickoff Reminder.docx",
      "3 TEMPLATE - School Led Kickoff Reminder.docx",
      "4 TEMPLATE - FY27 Save the Date.docx",
      "5 TEMPLATE - FY27 Kickoff.docx",
      "6 TEMPLATE - FY27 Mid Event.docx",
      "7 TEMPLATE - FY27 Final Social Media Reminder.docx",
      "8 TEMPLATE - FY27 Last Chance.docx",
    ]
  );
});

test("7. Security & correctness regressions: URL XSS rejection, OpenXML run preservation, bounded Excel scan, cascading page slices, filenames, aliases, and stale output reset", async () => {
  const { app, XLSX } = loadAppContext();

  // 1. URL scheme validation (XSS protection)
  assert.equal(app.normalizeHttpUrl("javascript:alert(1)"), "");
  assert.equal(app.normalizeHttpUrl("JAVASCRIPT:alert(1)"), "");
  assert.equal(app.normalizeHttpUrl("data:text/html,<script>alert(1)</script>"), "");
  assert.equal(app.normalizeHttpUrl("vbscript:msgbox(1)"), "");
  assert.equal(app.normalizeHttpUrl("file:///C:/Windows/win.ini"), "");
  assert.equal(app.normalizeHttpUrl("https://www2.heart.org/goto/test"), "https://www2.heart.org/goto/test");
  assert.equal(app.normalizeHttpUrl("http://www2.heart.org/goto/test"), "http://www2.heart.org/goto/test");
  assert.equal(app.normalizeHttpUrl("www2.heart.org/goto/test"), "https://www2.heart.org/goto/test");
  assert.equal(app.isSafePreviewHref("javascript:alert(1)"), false);
  assert.equal(app.isSafePreviewHref("https://heart.org"), true);
  assert.equal(app.isSafePreviewHref("mailto:test@heart.org"), true);

  // 2. setRunText preserves <w:drawing>, <w:br w:type="page"/>, <w:fldChar> and emits <w:tab/>
  const runXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r>
        <w:rPr><w:b/></w:rPr>
        <w:drawing/>
        <w:br w:type="page"/>
        <w:t>Hello</w:t>
        <w:tab/>
        <w:t>{{SchoolName}}</w:t>
      </w:r>
    </w:p>
  </w:body>
</w:document>`;
  const mergedRunXml = app.replaceTextInXmlString(runXml, { "{{SchoolName}}": "Oak\tElementary" });
  assert.ok(mergedRunXml.includes("<w:drawing"), "Expected <w:drawing> to be preserved");
  assert.ok(mergedRunXml.includes('type="page"'), "Expected page break <w:br w:type='page'/> to be preserved");
  assert.ok(mergedRunXml.includes("<w:tab"), "Expected <w:tab/> to be emitted for tab characters");
  assert.ok(mergedRunXml.includes("Oak") && mergedRunXml.includes("Elementary"));

  // 3. Bounded Excel scanning ignores inflated !ref (e.g. A1:Z1048576)
  const inflatedSheet = XLSX.utils.aoa_to_sheet([
    ["School Name", "Volunteer Name"],
    ["Oak Elementary", "Sam"],
  ]);
  inflatedSheet["!ref"] = "A1:Z1048576";
  const bounds = app.getPopulatedSheetBounds(inflatedSheet);
  assert.deepEqual(JSON.parse(JSON.stringify(bounds)), { s: { r: 0, c: 0 }, e: { r: 1, c: 1 } });

  // 4. Cascading unsorted atomicRanges in computeSafePageSlices
  const cascadingSec = {
    scrollHeight: 2100,
    querySelectorAll: () => [
      {
        // Earlier in DOM: 965..986 — only straddles AFTER second item pulls safeEnd down to 982
        getClientRects: () => [{ top: 965, bottom: 986, width: 400, height: 21 }],
      },
      {
        // Later in DOM: 985..1015 — straddles initial targetEnd (~997)
        getClientRects: () => [{ top: 985, bottom: 1015, width: 400, height: 30 }],
      },
    ],
  };
  const slices = app.computeSafePageSlices(cascadingSec, { top: 0, height: 2100 }, 1056);
  assert.ok(slices[0].endY <= 965, `Expected cascading snap above 965, got ${slices[0].endY}`);

  // 5. sanitizeFilename strips trailing dots & control chars; resolveOutputFileSpec handles $& safely
  assert.equal(app.sanitizeFilename("St. Jude Elem...  "), "St. Jude Elem");
  assert.equal(app.sanitizeFilename("Oak\x00\x1fSchool"), "OakSchool");
  const dollarInfo = app.buildReplacements({ "School Name": "Cash $& Elementary" });
  const dollarSpec = app.resolveOutputFileSpec(
    { name: "SCHOOL - Email 1 - Mth00.docx", category: "school", dateCol: null },
    { "School Name": "Cash $& Elementary" },
    dollarInfo
  );
  assert.equal(dollarSpec.outputName, "Cash $& Elementary - Email 1 - Mth00.docx");

  // 6. MERGE_KEY_ALIASES must not shadow an exact Excel column
  const bothColsRow = {
    "School Name": "Maple Elementary",
    "Gift Cards": "Exact Gift Cards Value",
    "Target Gift Cards": "Target Gift Cards Value",
  };
  const bothInfo = app.buildReplacements(bothColsRow);
  assert.equal(bothInfo.normalizedMap["giftcards"].value, "Exact Gift Cards Value");
  assert.equal(bothInfo.normalizedMap["targetgiftcards"].value, "Target Gift Cards Value");

  // 7. Loading a new Excel workbook clears stale generatedSchools & allZipBlob
  app.state.generatedSchools = [{ schoolIdx: 0, schoolName: "Old School", files: [] }];
  app.state.allZipBlob = new Blob(["old"]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["School Name"], ["New School"]]), "Comms");
  app.parseExcelBuffer(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }), "New.xlsx");
  assert.equal(app.state.generatedSchools.length, 0);
  assert.equal(app.state.allZipBlob, null);
});

test("8. Phase 1–4 improvements: date fallback guard, visible Comms preference, isGenerating lock, single-quote escape, template cache parity, and Shadow DOM isolation", async () => {
  const { app, XLSX, JSZip } = loadAppContext();

  // 1. parseExcelDateParts rejects non-date strings like "Email 1" or "TBD 1"
  assert.equal(app.parseExcelDateParts("Email 1"), null);
  assert.equal(app.parseExcelDateParts("TBD 1"), null);
  assert.equal(app.formatDateText("Email 1"), "");
  assert.equal(app.formatDateText("Jan 15, 2027"), "Jan 15");
  assert.equal(app.formatDateFilename("2027-02-03"), "Feb03");

  // 2. escapeHtml escapes single quotes as well
  assert.equal(app.escapeHtml(`O'Brien "School" <A & B>`), "O&#39;Brien &quot;School&quot; &lt;A &amp; B&gt;");

  // 3. selectWorksheetForMerge prefers a visible "Comms" sheet over a hidden "Comms" sheet
  const visWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(visWb, XLSX.utils.aoa_to_sheet([["School Name"], ["Hidden"]]), "comms");
  XLSX.utils.book_append_sheet(visWb, XLSX.utils.aoa_to_sheet([["School Name"], ["Visible"]]), "Comms ");
  visWb.Workbook = { Sheets: [{ Hidden: 1 }, { Hidden: 0 }] };
  assert.equal(app.selectWorksheetForMerge(visWb), "Comms ");

  // 4. state.isGenerating keeps generateBtn disabled even when schools & templates are ready
  const generateBtnStub = { disabled: false };
  const generateLabelStub = { textContent: "" };
  const origGetById = app.document.getElementById;
  app.document.getElementById = (id) => {
    if (id === "generateBtn") return generateBtnStub;
    if (id === "generateBtnLabel") return generateLabelStub;
    return origGetById(id);
  };
  app.state.schools = [{ "School Name": "Oak Elementary", _selected: true }];
  app.state.templates.set("school:test.docx", {
    id: "school:test.docx",
    name: "SCHOOL - Email 1 - Mth00.docx",
    category: "school",
    buf: new Uint8Array(),
  });
  app.state.isGenerating = false;
  app.updateGenerateButtonState();
  assert.equal(generateBtnStub.disabled, false);
  app.state.isGenerating = true;
  app.updateGenerateButtonState();
  assert.equal(generateBtnStub.disabled, true);
  app.state.isGenerating = false;
  app.document.getElementById = origGetById;

  // 5. prepareTemplateCache + cachedTemplate produces identical merged XML & rels to uncached merge
  const sampleTmplBuf = fs.readFileSync(path.join(SCHOOL_TMPL_DIR, "SCHOOL - Email 1 - Mth00.docx"));
  const mergeInfo = app.buildReplacements({
    "School Name": "Maple Ridge Elementary",
    "Comms Name": "Jordan Lee",
    "Friendly URL": "https://heart.org/mapleridge",
    "Kickoff Date": "2027-02-03",
    "Donations Due Date": "2027-02-24",
    Incentives: "Extra recess\nFree dress day",
  });
  const uncachedBytes = await app.generateMergedDocx(sampleTmplBuf, mergeInfo, { previewFast: false });
  const cachedTmpl = await app.prepareTemplateCache(sampleTmplBuf);
  const cachedBytes = await app.generateMergedDocx(sampleTmplBuf, mergeInfo, {
    previewFast: false,
    cachedTemplate: cachedTmpl,
  });
  const uncachedZip = await JSZip.loadAsync(uncachedBytes);
  const cachedZip = await JSZip.loadAsync(cachedBytes);
  const uncachedDocXml = await uncachedZip.file("word/document.xml").async("string");
  const cachedDocXml = await cachedZip.file("word/document.xml").async("string");
  assert.equal(cachedDocXml, uncachedDocXml);
  const uncachedRels = await uncachedZip.file("word/_rels/document.xml.rels").async("string");
  const cachedRels = await cachedZip.file("word/_rels/document.xml.rels").async("string");
  assert.equal(cachedRels, uncachedRels);

  // 6. getPreviewStageContainers creates a ShadowRoot when attachShadow is available
  const shadowChildren = [];
  const fakeShadow = {
    appendChild: (node) => shadowChildren.push(node),
    getElementById: (id) => shadowChildren.find((c) => c.id === id) || null,
  };
  const fakeDocPane = {
    shadowRoot: null,
    attachShadow() {
      this.shadowRoot = fakeShadow;
      return fakeShadow;
    },
    replaceChildren() {},
  };
  app.document.getElementById = (id) => (id === "studioDocPane" ? fakeDocPane : origGetById(id));
  app.document.createElement = (tag) => ({ tag, id: "", className: "", textContent: "" });
  const stage = app.getPreviewStageContainers();
  assert.equal(fakeDocPane.shadowRoot, fakeShadow);
  assert.equal(stage.styleEl.id, "docxStyleContainer");
  assert.equal(stage.renderEl.id, "docxRenderContainer");
  assert.ok(stage.renderEl.className.includes("fit-width"));
  app.document.getElementById = origGetById;
});

test("9. Critical & Required fixes: error cells, strict URLs/dates, <w:sym> XSS, @font-face hoisting, multi-school ZIP cache parity, stale output reset, and path hardening", async () => {
  const { app, XLSX, JSZip } = loadAppContext();

  // 1. SheetJS formula errors (t: "e") must not leak error codes (42 / #N/A), and placeholder URLs must clear
  const errWs = {
    A1: { t: "s", v: "School Name" },
    B1: { t: "s", v: "Comms Name" },
    C1: { t: "s", v: "Friendly URL" },
    D1: { t: "s", v: "Kickoff Date" },
    A2: { t: "s", v: "Cedar Elementary" },
    B2: { t: "e", v: 42, w: "#N/A" },
    C2: { t: "e", v: 42, w: "#N/A" },
    D2: { t: "e", v: 23, w: "#REF!" },
    A3: { t: "e", v: 42, w: "#N/A" }, // row whose School Name is #N/A must be skipped
    B3: { t: "s", v: "Sam" },
    "!ref": "A1:D3",
  };
  const errWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(errWb, errWs, "Comms");
  const parsedErr = app.parseExcelWorkbook(XLSX.write(errWb, { type: "buffer", bookType: "xlsx" }));
  assert.equal(parsedErr.normalizedRows.length, 2);
  app.parseExcelBuffer(XLSX.write(errWb, { type: "buffer", bookType: "xlsx" }), "Errors.xlsx");
  assert.equal(app.state.schools.length, 1);
  assert.equal(app.state.schools[0]["School Name"], "Cedar Elementary");
  assert.equal(app.state.schools[0]["Comms Name"], null);
  assert.equal(app.state.schools[0]["Friendly URL"], null);
  const cedarMerge = app.buildReplacements(app.state.schools[0]);
  assert.equal(cedarMerge.textMap["{{CommsName}}"], "");
  assert.equal(cedarMerge.friendlyUrl, "");

  assert.equal(app.normalizeHttpUrl(42), "");
  assert.equal(app.normalizeHttpUrl("TBD"), "");
  assert.equal(app.normalizeHttpUrl("N/A"), "");
  assert.equal(app.normalizeHttpUrl("Coming soon"), "");
  assert.equal(app.normalizeHttpUrl("http://TBD"), "");
  assert.equal(app.parseExcelDateParts("02/31/2027"), null);
  assert.equal(app.parseExcelDateParts("13/45/2027"), null);
  assert.deepEqual(
    JSON.parse(JSON.stringify(app.parseExcelDateParts("02/29/2028"))),
    { y: 2028, m: 2, d: 29 }
  );

  // 2. <w:sym> XSS neutralization in both XML merge engine and docx-preview renderSymbol, plus <parsererror> guard and intra-run order
  const symXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r>
        <w:sym w:font="Arial" w:char="20;&lt;img src=x onerror=alert(1)&gt;"/>
        <w:t>Hi {{SchoolName}}</w:t>
        <w:drawing/>
      </w:r>
    </w:p>
  </w:body>
</w:document>`;
  const sanitizedSymXml = app.replaceTextInXmlString(symXml, { "{{SchoolName}}": "Oak" });
  assert.ok(!sanitizedSymXml.includes("onerror="), "Expected unsafe w:char XSS payload to be stripped");
  const drawingIdx = sanitizedSymXml.indexOf("<w:drawing");
  const hiIdx = sanitizedSymXml.indexOf("Hi Oak");
  assert.ok(hiIdx >= 0 && drawingIdx > hiIdx, "Expected replaced text to stay before trailing <w:drawing>");

  const docxSrc = fs.readFileSync(path.join(ROOT_DIR, "vendor/docx-preview.min.js"), "utf8");
  const symMatch = docxSrc.match(/renderSymbol\(e\)\{[\s\S]*?\}/);
  assert.ok(symMatch && !symMatch[0].includes("innerHTML"), "docx-preview renderSymbol must not use innerHTML");

  const parserErrorXml = "<root><parsererror>bad</parsererror></root>";
  assert.throws(() => app.replaceTextInXmlString(parserErrorXml, { "{{SchoolName}}": "Oak" }), /Invalid OpenXML/);

  // 3. @font-face style hoisting in renderLivePreviewNow()
  const makeNodeContainer = (id) => ({
    id,
    className: "",
    childNodes: [],
    appendChild(n) {
      this.childNodes.push(n);
    },
    replaceChildren(...nodes) {
      this.childNodes = nodes;
    },
    querySelectorAll() {
      return [];
    },
    get textContent() {
      return this.childNodes.map((n) => n.textContent || "").join("\n");
    },
  });
  const fakeFontContainer = makeNodeContainer("docxFontStyleContainer");
  const fakeShadowStyle = makeNodeContainer("docxStyleContainer");
  const fakeShadowRender = makeNodeContainer("docxRenderContainer");
  const fakeShadowRoot = {
    getElementById: (id) =>
      id === "docxStyleContainer" ? fakeShadowStyle : id === "docxRenderContainer" ? fakeShadowRender : null,
  };
  const fakeDocPane = {
    scrollTop: 0,
    shadowRoot: fakeShadowRoot,
    attachShadow: () => fakeShadowRoot,
  };
  const origDoc = {
    getElementById: app.document.getElementById,
    createElement: app.document.createElement,
  };
  const origDocx = app.window.docx;
  app.document.getElementById = (id) => {
    if (id === "studioDocPane") return fakeDocPane;
    if (id === "docxFontStyleContainer") return fakeFontContainer;
    return origDoc.getElementById(id);
  };
  app.document.createElement = (tag) => makeNodeContainer(tag);
  app.window.docx = {
    async renderAsync(_bytes, bodyEl, styleEl) {
      styleEl.appendChild({ textContent: "@font-face { font-family: 'Aptos'; src: url(blob:font1); }" });
      styleEl.appendChild({ textContent: ".docx p { color: #222; }" });
      bodyEl.appendChild({ textContent: "Rendered Body", querySelectorAll: () => [] });
    },
  };
  app.state.templates.set("school:preview.docx", {
    id: "school:preview.docx",
    name: "SCHOOL - Email 1 - Mth00.docx",
    category: "school",
    buf: fs.readFileSync(path.join(SCHOOL_TMPL_DIR, "SCHOOL - Email 1 - Mth00.docx")),
  });
  app.state.preview.templateId = "school:preview.docx";
  app.state.preview.schoolIdx = -1;
  await app.renderLivePreviewNow();
  assert.equal(fakeFontContainer.childNodes.length, 1);
  assert.ok(fakeFontContainer.childNodes[0].textContent.includes("@font-face"));
  assert.equal(fakeShadowStyle.childNodes.length, 1);
  assert.ok(!fakeShadowStyle.childNodes[0].textContent.includes("@font-face"));
  app.document.getElementById = origDoc.getElementById;
  app.document.createElement = origDoc.createElement;
  app.window.docx = origDocx;

  // 4. Multi-school prepareTemplateCache ZIP entry & media SHA-256 parity
  const tmplBuf = fs.readFileSync(path.join(SCHOOL_TMPL_DIR, "SCHOOL - Email 1 - Mth00.docx"));
  const sharedCache = await app.prepareTemplateCache(tmplBuf);
  for (const sName of ["Oak Ridge Elementary", "Riverview High"]) {
    const mInfo = app.buildReplacements({
      "School Name": sName,
      "Comms Name": "Alex",
      "Friendly URL": `https://heart.org/${sName.toLowerCase().replace(/\s+/g, "")}`,
      "Kickoff Date": "2027-02-04",
      "Donations Due Date": "2027-02-25",
      Incentives: "Keychain\nT-shirt",
    });
    const uncached = await app.generateMergedDocx(tmplBuf, mInfo, { previewFast: false });
    const cached = await app.generateMergedDocx(tmplBuf, mInfo, {
      previewFast: false,
      cachedTemplate: sharedCache,
    });
    const uZip = await JSZip.loadAsync(uncached);
    const cZip = await JSZip.loadAsync(cached);
    assert.deepEqual(Object.keys(cZip.files).sort(), Object.keys(uZip.files).sort());
    for (const entryPath of Object.keys(cZip.files)) {
      if (cZip.files[entryPath].dir) continue;
      if (/^word\/(media|fonts)\//i.test(entryPath)) {
        assert.equal(
          sha256(await cZip.file(entryPath).async("nodebuffer")),
          sha256(await uZip.file(entryPath).async("nodebuffer"))
        );
      }
    }
    assert.equal(
      await cZip.file("word/document.xml").async("string"),
      await uZip.file("word/document.xml").async("string")
    );
  }

  // 5. Stale Step 4 invalidation, Windows reserved names, duplicate output names, and backslash ZIP paths
  app.state.generatedSchools = [{ schoolIdx: 0, schoolName: "Cedar Elementary", files: [] }];
  app.state.allZipBlob = new Blob(["stale"]);
  app.registerTemplateBuffer("Custom.docx", tmplBuf, "Custom.docx", null);
  assert.equal(app.state.generatedSchools.length, 0);
  assert.equal(app.state.allZipBlob, null);

  app.state.schools = [
    {
      "School Name": "Cedar Elementary",
      _selected: true,
      _original: { "School Name": "Cedar Elementary" },
      _modifiedCols: new Set(),
    },
  ];
  app.state.preview.schoolIdx = 0;
  app.state.generatedSchools = [{ schoolIdx: 0, schoolName: "Cedar Elementary", files: [] }];
  app.state.allZipBlob = new Blob(["stale2"]);
  app.handleInlineEditorInput({
    getAttribute: (k) => (k === "data-col" ? "School Name" : null),
    value: "Cedar Updated",
    closest: () => null,
  });
  assert.equal(app.state.generatedSchools.length, 0);
  assert.equal(app.state.allZipBlob, null);

  assert.equal(app.sanitizeFilename("CON"), "CON_");
  assert.equal(app.sanitizeFilename("aux.docx"), "aux_.docx");

  const usedOut = new Set();
  const dummyTmpl = { name: "SCHOOL - Extra.docx", category: "school", dateCol: null };
  const s1 = app.resolveOutputFileSpec(dummyTmpl, null, cedarMerge, null, usedOut);
  const s2 = app.resolveOutputFileSpec(dummyTmpl, null, cedarMerge, null, usedOut);
  assert.equal(s1.outputName, "Cedar Elementary - Extra.docx");
  assert.equal(s2.outputName, "Cedar Elementary - Extra (2).docx");

  const winZip = new JSZip();
  winZip.file("Secretary Emails\\2 TEMPLATE - FY27 Staff.docx", tmplBuf);
  const winZipBuf = await winZip.generateAsync({ type: "arraybuffer" });
  app.state.templates.clear();
  await app.ingestZipArchive({ arrayBuffer: async () => winZipBuf }, { syncStudio: false });
  assert.ok(app.state.templates.has("secretary:2 template - fy27 staff.docx"));
  assert.equal(
    app.state.templates.get("secretary:2 template - fy27 staff.docx").name,
    "2 TEMPLATE - FY27 Staff.docx"
  );
});

test("10. PDF export strips Email #1-#4 Subject header block on SCHOOL - Email 1..4 without altering .docx", async () => {
  const { app, JSZip } = loadAppContext();

  // 1. Verify target predicate matches only SCHOOL - Email 1..4 templates
  for (let n = 1; n <= 4; n++) {
    assert.equal(
      app.isSchoolEmailPdfHeaderStripTarget({
        name: `SCHOOL - Email ${n} - Mth00.docx`,
        category: "school",
      }),
      true
    );
    assert.equal(
      app.isSchoolEmailPdfHeaderStripTarget(`SCHOOL - Email ${n} - Mth00.docx`),
      true
    );
  }
  assert.equal(
    app.isSchoolEmailPdfHeaderStripTarget({
      name: "SCHOOL - Staff Email - Mon00.docx",
      category: "school",
    }),
    false
  );
  assert.equal(
    app.isSchoolEmailPdfHeaderStripTarget({
      name: "SCHOOL - FY27 Social Media.docx",
      category: "school",
    }),
    false
  );
  assert.equal(
    app.isSchoolEmailPdfHeaderStripTarget({
      name: "4 TEMPLATE - FY27 Save the Date.docx",
      category: "secretary",
    }),
    false
  );

  // 2. Verify all 4 real templates strip cleanly for PDF while leaving .docx intact
  const sampleRow = {
    "School Name": "Cedar Creek Elementary",
    "Comms Name": "Jordan Lee",
    "Volunteer Name": "Pat Taylor",
    "Friendly URL": "https://www2.heart.org/cedarcreek",
    "Google Drive Folder Link": "https://drive.google.com/drive/folders/cedar",
    "Kickoff Date": "2027-02-05",
    "Donations Due Date": "2027-02-26",
    "Save the Date": "2027-01-20",
    "Mid Event": "2027-02-12",
    "Last Chance": "2027-02-22",
    Incentives: "Raise $50 for keychain\nTop class wins pizza party",
    "Grab Bags": "Glow wristband grab bag",
  };
  const mergeInfo = app.buildReplacements(sampleRow);

  let email1MergedBytes = null;
  for (let n = 1; n <= 4; n++) {
    const fileName = `SCHOOL - Email ${n} - Mth00.docx`;
    const rawBuf = fs.readFileSync(path.join(SCHOOL_TMPL_DIR, fileName));
    const mergedBytes = await app.generateMergedDocx(rawBuf, mergeInfo, { previewFast: false });

    // Original .docx must retain the Email #N + Subject block
    const mergedZip = await JSZip.loadAsync(mergedBytes);
    const mergedParas = extractParagraphTexts(
      await mergedZip.file("word/document.xml").async("string"),
      app
    );
    const mergedNonEmpty = mergedParas.map((t) => t.trim()).filter(Boolean);
    assert.match(
      mergedNonEmpty[0],
      new RegExp(`^Email\\s*#\\s*${n}\\s*:`, "i"),
      `${fileName} .docx output should keep Email #${n} header`
    );
    assert.ok(
      mergedNonEmpty.some((t) => /^Subject\s*:/i.test(t)),
      `${fileName} .docx output should keep Subject line`
    );

    // Stripped PDF version must remove Email #N ... --- Subject ... --- and start at Hello Families
    const strippedBytes = await app.stripSchoolEmailHeaderBlockFromDocx(mergedBytes);
    const strippedZip = await JSZip.loadAsync(strippedBytes);
    const strippedXml = await strippedZip.file("word/document.xml").async("string");
    const strippedNonEmpty = extractParagraphTexts(strippedXml, app)
      .map((t) => t.trim())
      .filter(Boolean);

    assert.match(
      strippedNonEmpty[0],
      /^Hello Families[,!]/i,
      `${fileName} PDF-stripped output should start with Hello Families, got: ${strippedNonEmpty[0]}`
    );
    assert.equal(
      strippedNonEmpty.some((t) => new RegExp(`^Email\\s*#\\s*${n}\\s*:`, "i").test(t)),
      false,
      `${fileName} PDF-stripped output must not include Email #${n}`
    );
    assert.equal(
      strippedNonEmpty.some((t) => /^Subject\s*:/i.test(t) || /^[-—–_]{3,}$/.test(t)),
      false,
      `${fileName} PDF-stripped output must not include Subject or divider lines`
    );
    assert.ok(
      strippedNonEmpty.some((t) => t.includes("Raise $50 for keychain")),
      `${fileName} PDF-stripped output should preserve merged incentives`
    );
    if (n === 3 || n === 4) {
      assert.ok(
        strippedNonEmpty.some((t) => t.includes("Feb 26")),
        `${fileName} PDF-stripped output should preserve Donations Due Date`
      );
    }

    const relsPath = Object.keys(strippedZip.files).find((p) =>
      /^word\/_rels\/document\.xml\.rels$/i.test(p)
    );
    if (relsPath) {
      const relsXml = await strippedZip.file(relsPath).async("string");
      assert.ok(relsXml.includes("https://www2.heart.org/cedarcreek"));
    }

    if (n === 1) email1MergedBytes = mergedBytes;
  }

  // 3. Verify generatePdfFromDocxBytes honors stripEmailHeaderBlock flag
  const capturedRenderInputs = [];
  const makePdfDomEl = () => ({
    style: {},
    scrollHeight: 800,
    appendChild: () => {},
    remove: () => {},
    querySelectorAll: () => [],
    getBoundingClientRect: () => ({ top: 0, left: 0, width: 816, height: 800 }),
    getContext: () => ({ fillStyle: "", fillRect: () => {}, drawImage: () => {} }),
    toDataURL: () => "data:image/jpeg;base64,",
    width: 0,
    height: 0,
  });

  const origDocx = app.window.docx;
  const origHtml2Canvas = app.window.html2canvas;
  const origJspdf = app.window.jspdf;
  const origBody = app.document.body;
  const origCreateEl = app.document.createElement;

  app.document.body = { appendChild: () => {} };
  app.document.createElement = makePdfDomEl;
  app.window.html2canvas = async () => ({ width: 816, height: 800 });
  app.window.jspdf = {
    jsPDF: function MockJsPdf() {
      return {
        addPage: () => {},
        addImage: () => {},
        link: () => {},
        output: () => new ArrayBuffer(16),
      };
    },
  };
  app.window.docx = {
    async renderAsync(renderBytes) {
      capturedRenderInputs.push(renderBytes);
    },
  };

  try {
    await app.generatePdfFromDocxBytes(email1MergedBytes, { stripEmailHeaderBlock: true });
    await app.generatePdfFromDocxBytes(email1MergedBytes, { stripEmailHeaderBlock: false });
  } finally {
    app.window.docx = origDocx;
    app.window.html2canvas = origHtml2Canvas;
    app.window.jspdf = origJspdf;
    app.document.body = origBody;
    app.document.createElement = origCreateEl;
  }

  assert.equal(capturedRenderInputs.length, 2);

  const pdfStrippedZip = await JSZip.loadAsync(capturedRenderInputs[0]);
  const pdfStrippedParas = extractParagraphTexts(
    await pdfStrippedZip.file("word/document.xml").async("string"),
    app
  )
    .map((t) => t.trim())
    .filter(Boolean);
  assert.match(pdfStrippedParas[0], /^Hello Families,/i);

  const pdfUnstrippedZip = await JSZip.loadAsync(capturedRenderInputs[1]);
  const pdfUnstrippedParas = extractParagraphTexts(
    await pdfUnstrippedZip.file("word/document.xml").async("string"),
    app
  )
    .map((t) => t.trim())
    .filter(Boolean);
  assert.match(pdfUnstrippedParas[0], /^Email\s*#\s*1\s*:/i);
});

test("11. Dropping a .zip bundle into ingestFilesList propagates reloadedExcel and reloads editor", async () => {
  const { app, XLSX, JSZip } = loadAppContext();

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ["School Name", "Comms Name", "Friendly URL"],
    ["Pinehurst Elementary", "Sam Rivera", "https://www2.heart.org/pinehurst"],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, "Comms");
  const excelBuf = XLSX.write(wb, { type: "array", bookType: "xlsx" });

  const sampleDocx = fs.readFileSync(
    path.join(SCHOOL_TMPL_DIR, "SCHOOL - Email 1 - Mth00.docx")
  );
  const bundleZip = new JSZip();
  bundleZip.file("Comms Merge.xlsx", excelBuf);
  bundleZip.file("Templates/SCHOOL - Email 1 - Mth00.docx", sampleDocx);
  const zipArrayBuf = await bundleZip.generateAsync({ type: "arraybuffer" });

  const syncCalls = [];
  const origSyncStudio = app.syncLiveStudioControls;
  app.syncLiveStudioControls = (opts) => {
    syncCalls.push(opts);
    return origSyncStudio({ ...opts, triggerRender: false });
  };

  let ingestResult;
  try {
    ingestResult = await app.ingestFilesList([
      {
        file: {
          name: "bundle.zip",
          arrayBuffer: async () => zipArrayBuf,
        },
        path: "bundle.zip",
      },
    ]);
  } finally {
    app.syncLiveStudioControls = origSyncStudio;
  }

  assert.equal(ingestResult.reloadedExcel, true);
  assert.equal(ingestResult.loadedDocxCount, 1);
  assert.equal(app.state.schools.length, 1);
  assert.equal(app.state.schools[0]["School Name"], "Pinehurst Elementary");
  assert.ok(syncCalls.length >= 1);
  assert.equal(syncCalls[syncCalls.length - 1].reloadEditor, true);
  assert.equal(syncCalls[syncCalls.length - 1].triggerRender, true);
});
