/**
 * Outlook Drafting & Delay-Send Test Suite
 *
 * Run with:
 *   node --test tests/outlook-email.test.js
 */

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const { DOMParser, XMLSerializer } = require("./xml-dom-shim.js");

const ROOT_DIR = path.resolve(__dirname, "..");
const BUNDLE_DIR = path.join(ROOT_DIR, "KHC Communication - Templates");

function loadEmailAppContext() {
  const XLSX = require(path.join(ROOT_DIR, "vendor/xlsx.full.min.js"));
  const JSZip = require(path.join(ROOT_DIR, "vendor/jszip.min.js"));

  const mockElement = {
    addEventListener: () => {},
    classList: { add: () => {}, remove: () => {}, toggle: () => {} },
    querySelectorAll: () => [],
    querySelector: () => null,
    replaceChildren: () => {},
    setAttribute: () => {},
    getAttribute: () => "",
    closest: () => mockElement,
    style: {},
    innerHTML: "",
    textContent: "",
    value: "",
    checked: false,
    disabled: false,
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
    encodeURIComponent,
    setTimeout,
    clearTimeout,
    window: { XLSX, JSZip },
    document: {
      addEventListener: () => {},
      getElementById: () => mockElement,
      querySelector: () => mockElement,
      querySelectorAll: () => [],
      createElement: () => mockElement,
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
    "js/app.js",
  ];
  const combined = modules
    .map((relPath) => fs.readFileSync(path.join(ROOT_DIR, relPath), "utf8"))
    .join("\n;\n");
  vm.runInNewContext(`${combined}\n;this.state = state;`, sandbox);
  return { app: sandbox, XLSX, JSZip };
}

function collectAllDocxFiles(baseDir) {
  const out = [];
  if (!fs.existsSync(baseDir)) return out;
  for (const entry of fs.readdirSync(baseDir, { withFileTypes: true })) {
    const full = path.join(baseDir, entry.name);
    if (entry.isDirectory()) {
      if (entry.name.toLowerCase() === "output") continue;
      out.push(...collectAllDocxFiles(full));
    } else if (entry.name.toLowerCase().endsWith(".docx") && !entry.name.startsWith("~$")) {
      out.push(full);
    }
  }
  return out.sort();
}

test("1. Subject & body extraction covers all 4 Word layouts plus lists, tables, links, and inline PNGs", async () => {
  const { app, JSZip } = loadEmailAppContext();
  const samplePng = Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=",
    "base64"
  );

  async function buildDocx(bodyXml, { relsXml = null, numberingXml = null, withImage = false } = {}) {
    const zip = new JSZip();
    zip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <w:body>${bodyXml}</w:body>
</w:document>`
    );
    if (relsXml) zip.file("word/_rels/document.xml.rels", relsXml);
    if (numberingXml) zip.file("word/numbering.xml", numberingXml);
    if (withImage) zip.file("word/media/flyer1.png", samplePng);
    return zip.generateAsync({ type: "uint8array" });
  }

  // Pattern 1: Leading Subject: line + list + table + hyperlink + inline image
  const p1Docx = await buildDocx(
    `
    <w:p><w:r><w:t>Subject: Kids Heart Challenge Plan</w:t></w:r></w:p>
    <w:p><w:r><w:t>Hello Taylor!</w:t></w:r></w:p>
    <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>First bullet</w:t></w:r></w:p>
    <w:p><w:hyperlink r:id="rLink1"><w:r><w:t>Visit Page</w:t></w:r></w:hyperlink></w:p>
    <w:p><w:r><w:drawing><a:blip r:embed="rImg1"/></w:drawing></w:r></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell A</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    `,
    {
      withImage: true,
      relsXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rLink1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://www2.heart.org/oak" TargetMode="External"/>
  <Relationship Id="rImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/flyer1.png"/>
</Relationships>`,
      numberingXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="10"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>
</w:numbering>`,
    }
  );
  const res1 = await app.convertMergedDocxToEmail(p1Docx, {
    schoolName: "Oak Elementary",
    templateName: "1 TEMPLATE - FY27 Communication Plan.docx",
  });
  assert.equal(res1.subject, "Kids Heart Challenge Plan");
  assert.ok(!res1.plainText.startsWith("Subject:"));
  assert.ok(res1.plainText.startsWith("Hello Taylor!"));
  assert.ok(res1.htmlBody.includes("<ul"));
  assert.ok(res1.htmlBody.includes("<li>") || res1.htmlBody.includes("<li "));
  assert.ok(res1.htmlBody.includes("<table"));
  assert.ok(res1.htmlBody.includes('href="https://www2.heart.org/oak"'));
  assert.ok(res1.htmlBody.includes('src="cid:img1"'));
  assert.equal(res1.inlineAttachments.length, 1);
  assert.equal(res1.inlineAttachments[0]["@odata.type"], "#microsoft.graph.fileAttachment");
  assert.equal(res1.inlineAttachments[0].contentId, "img1");
  assert.equal(res1.inlineAttachments[0].isInline, true);
  assert.equal(res1.inlineAttachments[0].contentBytes, samplePng.toString("base64"));

  const previewHtml = app.buildPreviewHtmlWithInlineImages(res1.htmlBody, res1.previewDataUris);
  assert.ok(previewHtml.includes(`src="data:image/png;base64,${samplePng.toString("base64")}"`));

  // Pattern 2: School Package --- / Subject: / next line / --- block
  const p2Docx = await buildDocx(`
    <w:p><w:r><w:t>Email #1: Save the Date</w:t></w:r></w:p>
    <w:p><w:r><w:t>---</w:t></w:r></w:p>
    <w:p><w:r><w:t>Subject:</w:t></w:r></w:p>
    <w:p><w:r><w:t>Get Ready to Become a Lifesaver!</w:t></w:r></w:p>
    <w:p><w:r><w:t>---</w:t></w:r></w:p>
    <w:p><w:r><w:t>Hello Families,</w:t></w:r></w:p>
  `);
  const res2 = await app.convertMergedDocxToEmail(p2Docx, {
    schoolName: "Oak Elementary",
    templateName: "SCHOOL - Email 1 - Mth00.docx",
  });
  assert.equal(res2.subject, "Get Ready to Become a Lifesaver!");
  assert.equal(res2.plainText, "Hello Families,");

  // Pattern 3: Secretary top title before greeting preserves nested Subject: below
  const p3Docx = await buildDocx(`
    <w:p><w:r><w:t>Oak Elementary STAFF EMAIL</w:t></w:r></w:p>
    <w:p><w:r><w:t>Hello Stephanie!</w:t></w:r></w:p>
    <w:p><w:r><w:t>Subject: Nested Copy Paste Teacher Subject</w:t></w:r></w:p>
  `);
  const res3 = await app.convertMergedDocxToEmail(p3Docx, {
    schoolName: "Oak Elementary",
    templateName: "2 TEMPLATE - FY27 Staff.docx",
  });
  assert.equal(res3.subject, "Oak Elementary STAFF EMAIL");
  assert.ok(res3.plainText.startsWith("Hello Stephanie!"));
  assert.ok(res3.plainText.includes("Subject: Nested Copy Paste Teacher Subject"));

  // Pattern 4: Direct greeting fallback subject
  const p4Docx = await buildDocx(`
    <w:p><w:r><w:t>Hi Stephanie!</w:t></w:r></w:p>
    <w:p><w:r><w:t>Final reminder text.</w:t></w:r></w:p>
  `);
  const res4 = await app.convertMergedDocxToEmail(p4Docx, {
    schoolName: "Oak Elementary",
    templateName: "7 TEMPLATE - FY27 Last Chance.docx",
  });
  assert.equal(res4.subject, "Oak Elementary — FY27 Last Chance");
  assert.ok(res4.plainText.startsWith("Hi Stephanie!"));
});

test("2. All live workspace .docx templates convert cleanly with inline flyers and zero leftover placeholders", async () => {
  const { app } = loadEmailAppContext();
  const docxFiles = collectAllDocxFiles(BUNDLE_DIR);
  assert.ok(docxFiles.length >= 9, `Expected sample .docx templates under ${BUNDLE_DIR}`);

  const trackerPath = path.join(BUNDLE_DIR, "FY27 School Task Tracker - Amanda.xlsx");
  let row;
  let detectedDateCols = null;
  if (fs.existsSync(trackerPath)) {
    const parsed = app.parseExcelWorkbook(fs.readFileSync(trackerPath));
    row = parsed.normalizedRows[0];
    detectedDateCols = parsed.detectedDateCols;
  } else {
    row = {
      "School Name": "Ada Deer Elementary",
      "Comms Name": "Stephanie",
      "Comms Email": "comms@school.edu",
      "Volunteer Name": "Tammy",
      "Volunteer Email": "vol@school.edu",
      "Friendly URL": "https://heart.org/adadeer",
      "Google Drive Folder Link": "https://drive.google.com/drive/folders/adadeer",
      "Kickoff Date": "2027-01-04",
      "Donations Due Date": "2027-01-25",
      "Save the Date": "2026-12-14",
      "Save the Date Teacher Date": "2026-12-15",
      "Mid Event": "2027-01-13",
      "Mid Event Teacher Date": "2027-01-14",
      "Last Chance": "2027-01-20",
      "Last Chance Teacher Date": "2027-01-22",
      "Target Gift Cards": "$50 gift card incentive",
      Incentives: "Warmie raffle",
    };
  }

  const mergeInfo = app.buildReplacements(row, detectedDateCols);
  for (const filePath of docxFiles) {
    const fileName = path.basename(filePath);
    const buf = fs.readFileSync(filePath);
    const mergedBytes = await app.generateMergedDocx(buf, mergeInfo, { previewFast: true });
    const email = await app.convertMergedDocxToEmail(mergedBytes, {
      schoolName: row["School Name"],
      templateName: fileName,
    });

    assert.ok(email.subject.length > 0, `Empty subject for ${fileName}`);
    assert.ok(email.htmlBody.includes("<html") && email.plainText.length > 0, `Empty body for ${fileName}`);
    assert.equal(email.warnings.length, 0, `Unexpected warnings for ${fileName}: ${email.warnings.join("; ")}`);

    if (/save\s*the\s*date|kickoff\.docx$/i.test(fileName) && /TEMPLATE/i.test(fileName)) {
      assert.equal(email.inlineAttachments.length, 1, `Expected 1 inline flyer PNG in ${fileName}`);
      assert.ok(email.htmlBody.includes('src="cid:img1"'));
    }
    if (/social\s*media\.docx$/i.test(fileName)) {
      assert.equal(email.inlineAttachments.length, 8, `Expected 8 inline images in ${fileName}`);
    }
  }
});

test("3. Queue metadata, Sent-column safeguards, UTC 0x3FEF, validation rules, Power Automate JSON, and EML output", async () => {
  const { app, JSZip } = loadEmailAppContext();

  // Template schedule & recipient role resolution
  const kickoffReminderMeta = app.inferEmailMetaForTemplate(
    { name: "3 TEMPLATE - School Led Kickoff Reminder.docx", category: "secretary" },
    {
      "School Name": "Oak",
      "Date: School Led Kickoff Reminder": 46391,
      "Email #3: Kickoff Reminder": "Sent",
    }
  );
  assert.equal(kickoffReminderMeta.recipientRole, "volunteer");
  assert.equal(kickoffReminderMeta.isoDate, "2027-01-04");
  assert.equal(kickoffReminderMeta.isAlreadySent, true);

  // Future UTC 0x3FEF conversion
  const futureCheck = app.buildUtcIsoFromLocalDateAndTime("2099-05-15", "08:30", Date.UTC(2026, 0, 1));
  assert.ok(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:00Z$/.test(futureCheck.utcIso));
  assert.equal(futureCheck.isPast, false);

  const pastCheck = app.buildUtcIsoFromLocalDateAndTime("2020-01-10", "08:00", Date.UTC(2026, 0, 1));
  assert.equal(pastCheck.isPast, true);

  // Load 1 unsent & 1 already-sent school + 2 templates into Outlook Queue
  app.state.schools = [
    {
      "School Name": "Belleville Elementary",
      "Comms Email": "comms@belleville.edu",
      "Volunteer Email": "vol@belleville.edu",
      "Save the Date": "2099-04-01",
      "Kickoff Date": "2099-04-10",
      "Date: School Led Kickoff Reminder": "2099-04-09",
      "Email #4: Save the Date": "Sent",
      _selected: true,
      _modifiedCols: new Set(),
    },
  ];
  app.state.templates.clear();
  app.state.outlookQueue.selectedTemplateIds.clear();
  app.state.outlookQueue.initializedTemplateIds.clear();
  app.state.outlookQueue.userOverrides.clear();

  const makeSimpleDocx = async (text) => {
    const z = new JSZip();
    z.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body>
</w:document>`
    );
    return z.generateAsync({ type: "arraybuffer" });
  };

  app.registerTemplateBuffer(
    "4 TEMPLATE - FY27 Save the Date.docx",
    await makeSimpleDocx("Subject: Save the Date\nHello {{SchoolName}}!"),
    "Secretary Emails/4 TEMPLATE - FY27 Save the Date.docx"
  );
  app.registerTemplateBuffer(
    "3 TEMPLATE - School Led Kickoff Reminder.docx",
    await makeSimpleDocx("Subject: Kickoff Day!\nHi!"),
    "Secretary Emails/3 TEMPLATE - School Led Kickoff Reminder.docx"
  );

  app.state.outlookQueue.ccVolunteer = true;
  const items = await app.rebuildOutlookQueue();
  assert.equal(items.length, 2);

  const kickoffItem = items.find((it) => it.templateName.includes("Kickoff Reminder"));
  const saveDateItem = items.find((it) => it.templateName.includes("Save the Date"));

  // Already sent item is unchecked by default
  assert.equal(saveDateItem.isAlreadySent, true);
  assert.equal(saveDateItem.selected, false);
  // Kickoff reminder defaults To Volunteer Email and avoids duplicating Volunteer Email into CC
  assert.equal(kickoffItem.selected, true);
  assert.equal(kickoffItem.to, "vol@belleville.edu");
  assert.equal(kickoffItem.cc, "");
  // Save the Date routes to Comms Email and CCs Volunteer Email when ccVolunteer=true
  assert.equal(saveDateItem.to, "comms@belleville.edu");
  assert.equal(saveDateItem.cc, "vol@belleville.edu");

  // Validate Draft vs Schedule mode behavior on undated & past items
  const undated = { ...kickoffItem, sendDate: "" };
  assert.equal(app.validateOutlookQueueItem(undated, "draft").isValid, true);
  assert.equal(app.validateOutlookQueueItem(undated, "schedule").isValid, false);

  const pastItem = { ...kickoffItem, sendDate: "2020-01-01" };
  assert.equal(app.validateOutlookQueueItem(pastItem, "draft").isValid, true);
  assert.ok(app.validateOutlookQueueItem(pastItem, "draft").advisoryWarnings.length > 0);
  assert.equal(app.validateOutlookQueueItem(pastItem, "schedule").isValid, false);

  const missingTo = { ...kickoffItem, to: "not-an-email" };
  assert.equal(app.validateOutlookQueueItem(missingTo, "draft").isValid, false);

  // Power Automate payload schema check
  const payload = app.buildPowerAutomatePayloadForItem(kickoffItem, "schedule", Date.UTC(2026, 0, 1));
  assert.equal(payload.schemaVersion, 1);
  assert.equal(payload.mode, "schedule");
  assert.equal(payload.graphMessage.toRecipients[0].emailAddress.address, "vol@belleville.edu");
  assert.equal(payload.graphMessage.singleValueExtendedProperties[0].id, "SystemTime 0x3FEF");
  assert.ok(payload.scheduledSendUtc.endsWith("Z"));

  const undatedPayload = app.buildPowerAutomatePayloadForItem(undated, "draft", Date.UTC(2026, 0, 1));
  assert.equal(undatedPayload.mode, "draft");
  assert.equal(undatedPayload.scheduledSendUtc, null);
  assert.equal(undatedPayload.graphMessage.singleValueExtendedProperties, undefined);

  // RFC 5322 multipart/related EML check
  const eml = app.buildEmlFromQueueItem({
    ...kickoffItem,
    inlineAttachments: [
      {
        "@odata.type": "#microsoft.graph.fileAttachment",
        name: "flyer.png",
        contentType: "image/png",
        contentId: "img1",
        isInline: true,
        contentBytes: "AQID",
      },
    ],
  });
  assert.ok(eml.includes("X-Unsent: 1"));
  assert.ok(eml.includes("To: vol@belleville.edu"));
  assert.ok(eml.includes('Content-Type: multipart/related; boundary="'));
  assert.ok(eml.includes("Content-ID: <img1>"));
  assert.ok(eml.includes("AQID"));

  // Inner wrapper <div> carries base typography for Shadow DOM preview rendering
  assert.match(
    kickoffItem.htmlBody,
    /<div style="[^"]*font-family:Calibri[^"]*font-size:11pt[^"]*">/i
  );

  // CSV formula-injection guard & EML vs JSON manifest filenames
  assert.equal(app.buildCsvCell("=SUM(A1:A2)"), "\"'=SUM(A1:A2)\"");
  assert.equal(app.buildCsvCell("+123"), "\"'+123\"");
  assert.equal(app.buildCsvCell("-123"), "\"'-123\"");
  assert.equal(app.buildCsvCell("@cmd"), "\"'@cmd\"");

  const csvEntries = [
    {
      item: kickoffItem,
      validation: app.validateOutlookQueueItem(kickoffItem, "draft", Date.UTC(2026, 0, 1)),
    },
  ];
  const jsonCsv = app.buildQueueSummaryCsv(csvEntries);
  const emlCsv = app.buildQueueSummaryCsv(csvEntries, { fileExt: "eml" });
  assert.ok(jsonCsv.includes(`"${kickoffItem.slug}.json"`));
  assert.ok(emlCsv.includes(`"${kickoffItem.slug}.eml"`));
});
