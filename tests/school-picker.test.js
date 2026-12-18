/**
 * Autocomplete School Picker & Scoped Multi-School Batch Test Suite
 *
 * Run with:
 *   node --test tests/school-picker.test.js
 */

const test = require("node:test");
const assert = require("node:assert/strict");

const { loadStudioContext } = require("./test-harness.js");

function makeTrackerWorkbook(XLSX, rows) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    [
      "School Name",
      "Comms Name",
      "Comms Email",
      "Volunteer Name",
      "Volunteer Email",
      "Save the Date",
    ],
    ...rows,
  ]);
  XLSX.utils.book_append_sheet(wb, ws, "Comms");
  return XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
}

async function registerSimpleSecretaryTemplate(app, JSZip, fileName = "4 TEMPLATE - FY27 Save the Date.docx") {
  const z = new JSZip();
  z.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:t>Hello {{CommsName}} at {{SchoolName}}</w:t></w:r></w:p></w:body>
</w:document>`
  );
  const buf = await z.generateAsync({ type: "arraybuffer" });
  app.registerTemplateBuffer(fileName, buf, `Secretary Emails/${fileName}`, "secretary");
}

test("1. parseExcelBuffer starts with 0 schools selected and empty Live Preview / Outlook Queue", async () => {
  const { app, XLSX, JSZip, getEl } = loadStudioContext();
  await registerSimpleSecretaryTemplate(app, JSZip);

  const buf = makeTrackerWorkbook(XLSX, [
    ["Oak Ridge Elementary", "Alice Smith", "alice@oak.edu", "Bob Jones", "bob@oak.edu", "2099-03-10"],
    ["Riverview High", "Carol Lee", "carol@river.edu", "Dan Kim", "dan@river.edu", "2099-03-15"],
  ]);
  app.parseExcelBuffer(buf, "FY27_Tracker.xlsx");

  assert.equal(app.state.schools.length, 2);
  assert.equal(app.state.schools[0]._selected, false);
  assert.equal(app.state.schools[1]._selected, false);
  assert.equal(app.state.preview.schoolIdx, -1);
  assert.deepEqual(Array.from(app.getSelectedSchoolIndices()), []);
  assert.equal(app.getActivePreviewSchool(), null);

  assert.equal(getEl("previewSchoolSelect").disabled, true);
  assert.equal(getEl("generateBtn").disabled, true);
  assert.equal(getEl("selectedSchoolsCount").textContent, "0");
  assert.equal(getEl("schoolPickerCountPill").textContent, "0 of 2 selected");
  assert.equal(getEl("addAllSchoolsBtn").disabled, false);
  assert.equal(getEl("clearSelectedSchoolsBtn").disabled, true);
  assert.equal(getEl("schoolSearchInput").disabled, false);

  const queueItems = await app.rebuildOutlookQueue();
  assert.equal(queueItems.length, 0);
});

test("2. getMatchingSchoolsForQuery matches case-insensitively on School Name only and ranks matches", () => {
  const { app, XLSX } = loadStudioContext();
  const buf = makeTrackerWorkbook(XLSX, [
    ["Lincoln Park School", "UniqueComms", "unique.comms@test.edu", "UniqueVolunteer", "vol@test.edu", "2099-01-10"],
    ["North Oak Academy", "Jane", "jane@north.edu", "Mark", "mark@north.edu", "2099-01-11"],
    ["Oakwood Elementary", "Sara", "sara@oakwood.edu", "Tom", "tom@oakwood.edu", "2099-01-12"],
    ["Redwood Oakview", "Pat", "pat@red.edu", "Sue", "sue@red.edu", "2099-01-13"],
    ["Maple Crest", "Oak Person", "oak.contact@maple.edu", "Oak Volunteer", "oak.vol@maple.edu", "2099-01-14"],
  ]);
  app.parseExcelBuffer(buf, "SearchTest.xlsx");

  // Case-insensitive School Name search ranks: prefix ("Oakwood") > word boundary ("North Oak") > substring ("Redwood Oakview")
  const oakRes = app.getMatchingSchoolsForQuery("oAk");
  assert.deepEqual(
    Array.from(oakRes.matches, (m) => m.name),
    ["Oakwood Elementary", "North Oak Academy", "Redwood Oakview"]
  );
  assert.equal(oakRes.alreadySelectedCount, 0);
  assert.equal(oakRes.totalAvailableCount, 5);

  // Must NOT match contact names or contact emails when School Name does not contain the query
  assert.equal(app.getMatchingSchoolsForQuery("UniqueComms").matches.length, 0);
  assert.equal(app.getMatchingSchoolsForQuery("UniqueVolunteer").matches.length, 0);
  assert.equal(app.getMatchingSchoolsForQuery("unique.comms@test.edu").matches.length, 0);
  assert.equal(app.getMatchingSchoolsForQuery("vol@test.edu").matches.length, 0);
  assert.equal(app.getMatchingSchoolsForQuery("Maple Crest").matches.length, 1);

  // Adding a school excludes it from unselected matches and increments alreadySelectedCount
  const oakwoodIdx = oakRes.matches[0].idx;
  app.addSchoolToBatch(oakwoodIdx);
  const afterAdd = app.getMatchingSchoolsForQuery("oak");
  assert.deepEqual(
    Array.from(afterAdd.matches, (m) => m.name),
    ["North Oak Academy", "Redwood Oakview"]
  );
  assert.equal(afterAdd.alreadySelectedCount, 1);
  assert.equal(afterAdd.totalAvailableCount, 4);
});

test("3. highlightSchoolNameMatch safely escapes HTML while highlighting the matched substring", () => {
  const { app } = loadStudioContext();

  const escaped = app.highlightSchoolNameMatch(`St. <Mary's> "Oak" & Prep`, "oak");
  assert.ok(!escaped.includes("<Mary"));
  assert.ok(escaped.includes("&lt;Mary&#39;s&gt;"));
  assert.ok(escaped.includes('<mark class="search-match">Oak</mark>'));

  const noMatch = app.highlightSchoolNameMatch(`<script>alert(1)</script>`, "missing");
  assert.equal(noMatch, "&lt;script&gt;alert(1)&lt;/script&gt;");
});

test("4. Multi-school batch add/remove/addAll/clearAll, dropdown scoping, Outlook queue scoping, and Excel reload reset", async () => {
  const { app, XLSX, JSZip, getEl } = loadStudioContext();
  await registerSimpleSecretaryTemplate(app, JSZip);

  const buf1 = makeTrackerWorkbook(XLSX, [
    ["Alpha Elementary", "Amy", "amy@alpha.edu", "Vic", "vic@alpha.edu", "2099-04-01"],
    ["Beta Middle", "Ben", "ben@beta.edu", "Val", "val@beta.edu", "2099-04-02"],
    ["Gamma High", "Gia", "gia@gamma.edu", "Vern", "vern@gamma.edu", "2099-04-03"],
  ]);
  app.parseExcelBuffer(buf1, "Batch1.xlsx");

  // Mock previewSchoolSelect.options so updateActiveSchoolDropdownLabel can be verified by option value
  const mockSelect = getEl("previewSchoolSelect");
  const opt0 = { value: "0", textContent: "Alpha Elementary" };
  const opt2 = { value: "2", textContent: "Gamma High" };
  mockSelect.options = [opt0, opt2];

  // Add Gamma (idx 2) then Alpha (idx 0)
  app.addSchoolToBatch(2);
  assert.equal(app.state.preview.schoolIdx, 2);
  assert.deepEqual(Array.from(app.getSelectedSchoolIndices()), [2]);

  app.addSchoolToBatch(0);
  assert.equal(app.state.preview.schoolIdx, 0);
  assert.deepEqual(Array.from(app.getSelectedSchoolIndices()), [2, 0]);
  assert.equal(app.getActivePreviewSchool()["School Name"], "Alpha Elementary");
  assert.equal(getEl("selectedSchoolsCount").textContent, "2");
  assert.equal(getEl("generateBtn").disabled, false);

  // Verify updateActiveSchoolDropdownLabel updates the option matching value="2", NOT options[2]
  app.state.schools[2]["School Name"] = "Gamma Charter";
  app.state.schools[2]._modifiedCols.add("School Name");
  app.updateActiveSchoolDropdownLabel(2);
  app.renderSchoolsTable();
  assert.equal(opt2.textContent, "Gamma Charter • (1 edited)");
  assert.equal(opt0.textContent, "Alpha Elementary");

  // Step 3 table and Outlook Queue only include the 2 picked schools
  const tbodyHtml = getEl("schoolsTableBody").innerHTML;
  assert.ok(tbodyHtml.includes("Alpha Elementary"));
  assert.ok(tbodyHtml.includes("Gamma Charter"));
  assert.ok(!tbodyHtml.includes("Beta Middle"));
  assert.ok(tbodyHtml.includes("remove-school-row-btn"));

  const queueTwo = await app.rebuildOutlookQueue();
  assert.equal(queueTwo.length, 2);
  assert.deepEqual(
    Array.from(queueTwo, (it) => it.schoolName),
    ["Gamma Charter", "Alpha Elementary"]
  );

  // Remove currently previewed school (Alpha idx 0) -> switches preview to remaining Gamma (idx 2)
  app.removeSchoolFromBatch(0);
  assert.deepEqual(Array.from(app.getSelectedSchoolIndices()), [2]);
  assert.equal(app.state.preview.schoolIdx, 2);

  // Remove last school -> resets preview and disables generate button
  app.removeSchoolFromBatch(2);
  assert.deepEqual(Array.from(app.getSelectedSchoolIndices()), []);
  assert.equal(app.state.preview.schoolIdx, -1);
  assert.equal(app.getActivePreviewSchool(), null);
  assert.equal(getEl("generateBtn").disabled, true);
  assert.equal(getEl("selectedSchoolsCount").textContent, "0");

  // Add All adds all 3 schools and enables Clear All
  app.addAllSchoolsToBatch();
  assert.deepEqual(Array.from(app.getSelectedSchoolIndices()), [0, 1, 2]);
  assert.equal(app.state.preview.schoolIdx, 0);
  assert.equal(getEl("addAllSchoolsBtn").disabled, true);
  assert.equal(getEl("clearSelectedSchoolsBtn").disabled, false);

  const queueAll = await app.rebuildOutlookQueue();
  assert.equal(queueAll.length, 3);

  // Clear All empties batch again
  app.clearSelectedSchoolsBatch();
  assert.deepEqual(Array.from(app.getSelectedSchoolIndices()), []);
  assert.equal(app.state.preview.schoolIdx, -1);

  // Uploading a new Excel workbook resets selection state cleanly
  app.addSchoolToBatch(1);
  assert.equal(app.getSelectedSchoolIndices().length, 1);
  const buf2 = makeTrackerWorkbook(XLSX, [
    ["Delta Academy", "Dan", "dan@delta.edu", "Eva", "eva@delta.edu", "2099-05-01"],
  ]);
  app.parseExcelBuffer(buf2, "Batch2.xlsx");
  assert.equal(app.state.schools.length, 1);
  assert.deepEqual(Array.from(app.getSelectedSchoolIndices()), []);
  assert.equal(app.state.preview.schoolIdx, -1);
  assert.equal(app.state.schoolPicker.query, "");
});
