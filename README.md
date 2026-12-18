# AHA Communications Generator (KHC Communication Merge Studio)

A fast, zero-backend web application that automates generating personalized school communication packages and secretary email reminders for the **American Heart Association's Kids Heart Challenge (KHC)**.

Upload a master **Comms Merge (`.xlsx`)** spreadsheet alongside **Word (`.docx`)** templates—or drop an entire project folder / `.zip` archive—and the app lets you **preview merged Word documents in real time**, **override school fields inline**, and export ready-to-send Word documents organized into per-school folders.

> **100% Client-Side & Offline-Ready:** All spreadsheet parsing, live Word rendering, OpenXML document merging, and ZIP packaging happen locally in your browser. No school data or files are ever uploaded to an external server.

---

## Key Features

- **One-Drop Bundle Loading:** Drag and drop an entire `KHC Communication - Templates` folder or `.zip` bundle to load `Comms Merge.xlsx`, all **School Package Templates** (`Templates/`), and all **Secretary Emails** (`Secretary Emails/`) at once (automatically skipping Office lock files like `~$*`, hidden files, `__MACOSX`, and existing `Output` folders).
- **Toggleable Template Groups & Subfolder Routing:**
  - **School Package Templates (`Templates/`):** Saved directly in `<School Name>/`, replacing `SCHOOL` with the sanitized school name and `Mth00` / `Mon00` with compact `MMMDD` dates.
  - **Secretary Emails (`Secretary Emails/`):** Toggleable group saved into `<School Name>/Secretary Emails/`, replacing `TEMPLATE` (and `SCHOOL`) with the school name.
- **Real-Time Document Preview & Inline Field Overrides:**
  - Renders true Word page layouts (fonts, colors, embedded flyer/social graphics, tables, and merged hyperlinks) right in the browser using `docx-preview` (isolated in a Shadow DOM so document styles never leak into the app UI).
  - Shows a **Template Fields** status bar in Live Preview listing every `{{...}}` placeholder in the active template and whether it matched an Excel column.
  - Edit any school's name, contacts, dates, incentives, URLs, or template-specific **Extra Merge Fields** in the **Inline Field Overrides** sidebar and watch the Word document update live as you type—without losing scroll position.
  - Inline overrides carry directly into batch generation (with a one-click **Reset School** option to revert to the original Excel values).
- **Formatting-Safe `.docx` Merge Engine:** Edits OpenXML (`word/document.xml`, headers, footers, and content controls) directly—resolving placeholders case-insensitively even when Word splits `{{Tags}}` across multiple XML text runs—while preserving character formatting and line breaks.
- **Automatic Hyperlink Replacement:** Rewrites placeholder hyperlink targets inside Word relationship files (`word/_rels/*.rels`) so clickable links point directly to each school's KHC Friendly URL and Google Drive folder.
- **Outlook Drafting & Exchange Online Delay-Send Queue (Step 4B):**
  - Converts merged `.docx` templates into Outlook-safe HTML (`cid:` inline flyer images, merged clickable links, bullet lists, and tables) via `js/docx-to-email.js` and lets you edit recipients (`To` / `CC`), `Subject`, send date, and local send time per school/email before exporting.
  - Supports **Drafts Only** (review/edit in New Outlook first, then schedule via Flow 2), **Auto-Schedule Send** (Exchange Online server-side `SystemTime 0x3FEF`), OneDrive folder export, Power Automate `.zip` export, and offline `.eml` drafts (`X-Unsent: 1`). See [docs/POWER_AUTOMATE_SETUP.md](docs/POWER_AUTOMATE_SETUP.md) for the zero-Entra-ID Power Automate setup.
- **Flexible Export Options (`.docx`, `.pdf`, or Both):**
  - Choose **Word (`.docx`)**, **PDF (`.pdf`)**, or **Both (`.docx` + `.pdf`)** for batch generation—preserving Word layout, embedded images/fonts, smart multi-page breaks, and clickable hyperlinks in every PDF.
  - Download a single merged `.docx` or `.pdf` straight from the Live Preview toolbar.
  - Download all generated school folders (including `Secretary Emails/` subfolders) as `KHC_Communications_Output.zip`.
  - Write school folders and `Secretary Emails/` subfolders directly to a local `Output` directory (via the File System Access API in Chrome/Edge).

---

## Getting Started

No build step, local server, or installation is required:

1. Clone or download this repository.
2. Open `index.html` directly in any modern web browser (Chrome, Edge, Firefox, or Safari), or host the repository as a static site (e.g., via GitHub Pages).
   - **Works Offline:** [SheetJS (`xlsx`)](https://sheetjs.com/), [JSZip](https://stuk.github.io/jszip/), [docx-preview](https://github.com/VolodymyrBaydalka/docxjs), [html2canvas](https://html2canvas.hertzen.com/), and [jsPDF](https://github.com/parallax/jsPDF) are all bundled locally in `vendor/`, so the app runs without an internet connection.

---

## Usage Workflow

1. **Upload Your Spreadsheet (Step 1) — Word Templates Pre-Loaded (Step 2):**
   - On startup, all **15 `Updated Templates/`** (`6` School Package + `9` Secretary Emails) load automatically in **Step 2** — fetching the live `.docx` files over `http(s)://` or reading the offline fallback bundle (`js/default-bundle.js`) when opened directly via `file://`.
   - Upload your KHC tracker `.xlsx` spreadsheet in **Step 1** (or drop a full folder / `.zip` onto the **Quick Load** banner to load both spreadsheet and custom templates at once). Click **Load Defaults** in Step 2 anytime to revert back to the built-in `Updated Templates/`.
   - Toggle **School Package Templates** and/or **Secretary Emails** checkboxes depending on which groups you want to generate.
2. **Review Schools & Customize Live (Step 3 & Live Preview Studio):**
   - Click any loaded template chip in Step 2 or **Live Preview** on any school row in Step 3 to open that school + template in the **Real-Time Document Preview & Inline Editor**.
   - Optionally tweak incentives, dates, contact names, or URLs on the left and watch the rendered Word page update instantly, or click **Download This .docx** for a quick single-file export.
   - Click **Generate Documents** to merge all selected schools and enabled template groups.
3. **Export Generated Packages (Step 4):**
   - Click **Download All (.zip)**, **Save Directly to Output Folder**, or preview/download individual school archives and files.

---

## Excel Columns & Template Placeholders

The app automatically selects the **`Comms`** tab (or legacy **`Comms Mail Merge`** tab, falling back to the first visible sheet containing `School Name`), auto-detects the header row (even when Row 1 is a section banner), collapses multi-line headers, and cleans formula-blank `0` / `12/30/1899` artifacts. Rows with a blank `School Name` are skipped.

Every `{{Placeholder}}` in a Word template is matched dynamically and case-insensitively (ignoring spaces and punctuation) against **all** columns present in the Excel sheet—including extra columns such as `Target Gift Cards` (`{{GiftCards}}` / `{{TargetGiftCards}}`) and `Grab Bags` (`{{GrabBags}}`). Core columns map as follows:

| Excel Column Header | Word Text Placeholder(s) | Output Formatting |
| :--- | :--- | :--- |
| `School Name` | `{{SchoolName}}` | Plain text; also used for output folder & file names |
| `Volunteer Name` | `{{VolunteerName}}` | Plain text |
| `Comms Name` | `{{CommsName}}`, `{{COMMSNAME}}` | Plain text |
| `Friendly URL` | `{{FriendlyURL}}` | Plain text + replaces `https://replace-me` hyperlinks |
| `Google Drive Folder Link` | `{{GoogleDriveFolderLink}}` | Plain text + replaces `https://replace-google-folder` hyperlinks |
| `Kickoff Date` | `{{KickoffDate}}` | `MMM DD` (e.g., `Feb 03`) |
| `Donations Due Date` | `{{DonationsDueDate}}` | `MMM DD` |
| `Incentives` | `{{Incentives}}` | Multi-line bulleted list (`• Item`) |
| `Save the Date` | `{{SaveTheDate}}` | `MMM DD` |
| `Save the Date Teacher Date` | `{{SaveTheDateTeacherDate}}`, `{{SaveTheDateDate}}` | `MMM DD` |
| `Mid Event` | `{{MidEvent}}` | `MMM DD` |
| `Mid Event Teacher Date` | `{{MidEventTeacherDate}}`, `{{MidEventDate}}` | `MMM DD` |
| `Last Chance` | `{{LastChance}}` | `MMM DD` |
| `Last Chance Teacher Date` | `{{LastChanceTeacherDate}}`, `{{LastChanceDate}}` | `MMM DD` |

*(Optional columns `Volunteer Email`, `Comms Email`, `Staff Email Date`, and `Final Social Media` also map to `{{VolunteerEmail}}`, `{{CommsEmail}}`, `{{StaffEmailDate}}`, and `{{FinalSocialMedia}}` when present.)*

### Hyperlink Placeholders in Word Templates

- `https://replace-me` → Replaced with the school's **Friendly URL**
- `https://replace-google-folder` → Replaced with the school's **Google Drive Folder Link**

---

## Expected Word Templates & Output Paths

### 1. School Package Templates (`Templates/` → `<School Name>/`)

| Template Filename | Date Column for `Mth00` / `Mon00` | Example Output Path |
| :--- | :--- | :--- |
| `SCHOOL - Email 1 - Mth00.docx` | `Save the Date` | `Oak Elementary/Oak Elementary - Email 1 - Jan27.docx` |
| `SCHOOL - Email 2 - Mth00.docx` | `Kickoff Date` | `Oak Elementary/Oak Elementary - Email 2 - Feb03.docx` |
| `SCHOOL - Email 3 - Mth00.docx` | `Mid Event` | `Oak Elementary/Oak Elementary - Email 3 - Feb10.docx` |
| `SCHOOL - Email 4 - Mth00.docx` | `Last Chance` | `Oak Elementary/Oak Elementary - Email 4 - Feb17.docx` |
| `SCHOOL - Staff Email - Mon00.docx` | `Save the Date` | `Oak Elementary/Oak Elementary - Staff Email - Jan27.docx` |
| `SCHOOL - FY27 Social Media.docx` | *(None)* | `Oak Elementary/Oak Elementary - FY27 Social Media.docx` |

### 2. Secretary Emails (`Secretary Emails/` → `<School Name>/Secretary Emails/`)

| Template Filename | Example Output Path |
| :--- | :--- |
| `1 TEMPLATE - FY27 Communication Plan.docx` | `Oak Elementary/Secretary Emails/1 Oak Elementary - FY27 Communication Plan.docx` |
| `2 TEMPLATE - FY27 Staff.docx` | `Oak Elementary/Secretary Emails/2 Oak Elementary - FY27 Staff.docx` |
| `3 TEMPLATE - AHA Led Kickoff Reminder.docx` | `Oak Elementary/Secretary Emails/3 Oak Elementary - AHA Led Kickoff Reminder.docx` |
| `3 TEMPLATE - School Led Kickoff Reminder.docx` | `Oak Elementary/Secretary Emails/3 Oak Elementary - School Led Kickoff Reminder.docx` |
| `4 TEMPLATE - FY27 Save the Date.docx` | `Oak Elementary/Secretary Emails/4 Oak Elementary - FY27 Save the Date.docx` |
| `5 TEMPLATE - FY27 Kickoff.docx` | `Oak Elementary/Secretary Emails/5 Oak Elementary - FY27 Kickoff.docx` |
| `6 TEMPLATE - FY27 Mid Event.docx` | `Oak Elementary/Secretary Emails/6 Oak Elementary - FY27 Mid Event.docx` |
| `7 TEMPLATE - FY27 Final Social Media Reminder.docx` | `Oak Elementary/Secretary Emails/7 Oak Elementary - FY27 Final Social Media Reminder.docx` |
| `8 TEMPLATE - FY27 Last Chance.docx` | `Oak Elementary/Secretary Emails/8 Oak Elementary - FY27 Last Chance.docx` |

---

## Project Structure

- `index.html` — Single-page layout with upload dropzones, template group toggles, Live Preview Studio, Step 3 schools table, and Step 4B Outlook Queue / Preview Modal.
- `js/` — Modular zero-build classic `<script>` pipeline loaded strictly one-way (`formatting.js` → `dom-utils.js` → `excel-parser.js` → `docx-merge.js` → `docx-to-email.js` → `pdf-export.js` → `state.js` → `default-manifest.js` → `default-loader.js` → `tables-ui.js` → `studio-ui.js` → `outlook-queue.js` → `ingestion.js` → `batch-export.js` → `app.js`).
- `js/default-bundle.js` & `scripts/build-defaults.js` — Offline `file://` base64 fallback bundle for `Updated Templates/`. Whenever you edit those default `.docx` template files on disk, run `node scripts/build-defaults.js` to refresh the offline bundle and manifest.
- `docs/POWER_AUTOMATE_SETUP.md` — Step-by-step setup guide and Graph JSON schemas for Standard-license Power Automate flows + New Outlook Delay Send.
- `styles.css` — Responsive UI styling, split-pane studio editor, Outlook queue table, and system font stack (zero external network requests).
- `vendor/` — Locally bundled `xlsx.full.min.js` (v0.18.5), `jszip.min.js` (v3.10.1), `docx-preview.min.js` (v0.3.3), `html2canvas.min.js` (v1.4.1), and `jspdf.umd.min.js` (v2.5.2) for full offline execution.
- `tests/` — Automated zero-dependency Node test suites (`template-to-output.test.js`, `outlook-email.test.js`, and `default-uploads.test.js`).
- `LICENSE` — Apache License 2.0.

---

## Running Tests

To run all automated test suites (requires Node.js 18+; no `npm install` needed):

```powershell
node --test tests/template-to-output.test.js tests/outlook-email.test.js tests/default-uploads.test.js
```

The test suite validates `KHC Communication - Templates/` end-to-end:
1. **1:1 Folder & Filename Verification:** Confirms `Output/<School Name>/` and `Output/<School Name>/Secretary Emails/` match the exact expected filenames from `Comms Merge.xlsx`, `Templates/` (6 files), and `Secretary Emails/` (8 files).
2. **Input Template ↔ Saved `Output/` Comparison (All 14 `.docx` Files):** Compares every input `.docx` directly against its corresponding saved `.docx` in `Output/` (and a fresh `app.js` merge) for paragraph-by-paragraph text & placeholder replacement, `.rels` hyperlink updates, SHA-256 embedded media/font integrity, and `docx-preview` parsing.
3. **Inline Overrides & Reset:** Verifies live field edits update the merged `.docx` output and reset cleanly to the spreadsheet baseline.

## License

Licensed under the [Apache License, Version 2.0](LICENSE).
