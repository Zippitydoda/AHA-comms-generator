# AHA Communications Generator (KHC Communication Merge Studio)

A fast, zero-backend web application that automates generating personalized school communication packages for the **American Heart Association's Kids Heart Challenge (KHC)**.

Upload a master **Comms Merge (`.xlsx`)** spreadsheet alongside **Word (`.docx`)** templates—or drop an entire project folder / `.zip` archive—and the app merges school details, event schedules, bulleted incentives, and custom hyperlinks into ready-to-send Word documents organized into per-school folders.

> **100% Client-Side Privacy:** All spreadsheet parsing, OpenXML document merging, and ZIP packaging happen locally in your browser. No school data or files are ever uploaded to an external server.

---

## Key Features

- **One-Drop Bundle Loading:** Drag and drop an entire `KHC Communication - Templates` folder or `.zip` bundle to load the Excel workbook and all Word templates at once (automatically skipping Office lock files like `~$*`, hidden files, `__MACOSX`, and existing `Output` folders), or upload files individually.
- **Spreadsheet Validation & Interactive Preview:** Verifies all 14 merge columns, previews parsed dates, incentives, and URLs per school, and lets you select or deselect individual schools before running a batch.
- **Formatting-Safe `.docx` Merge Engine:** Edits OpenXML (`word/document.xml`, headers, and footers) directly—resolving placeholders even when Word splits `{{Tags}}` across multiple XML text runs—while preserving fonts, colors, bold/italic styling, and line breaks.
- **Automatic Hyperlink Replacement:** Rewrites placeholder hyperlink targets inside Word relationship files (`word/_rels/*.rels`) so clickable text links point directly to each school's KHC Friendly URL and Google Drive folder.
- **Smart Date & Filename Formatting:**
  - Formats dates inside document text as `MMM DD` (e.g., `Oct 14`), handling Excel serial numbers, ISO dates, and US date strings without timezone shifts.
  - Formats multi-line incentives into clean `•` bullet lists.
  - Renames output files by replacing `SCHOOL` with the sanitized school name and `Mth00` / `Mon00` with compact `MMMDD` dates (e.g., `Lincoln Elementary - Email 1 - Oct07.docx`).
- **Flexible Export Options:**
  - Download all generated school folders at once as `KHC_Communications_Output.zip`.
  - Write school subfolders directly to an `Output` folder on your computer (supported in Chromium browsers such as Chrome and Edge via the File System Access API).
  - Download a single school's `.zip` archive or individual `.docx` files on demand.

---

## Getting Started

No build step, local server, or installation is required:

1. Clone or download this repository.
2. Open `index.html` directly in any modern web browser (Chrome, Edge, Firefox, or Safari), or host the repository as a static site (e.g., via GitHub Pages).
   - **Works Offline:** [SheetJS (`xlsx`)](https://sheetjs.com/) and [JSZip](https://stuk.github.io/jszip/) are bundled locally in `vendor/`, so the app works without an internet connection.

---

## Usage Workflow

1. **Load Inputs (Quick Load or Steps 1 & 2):**
   - Drop your project folder or `.zip` onto the **Quick Load** banner, **or** upload `Comms Merge.xlsx` in **Step 1** and the `SCHOOL - *.docx` templates in **Step 2**.
2. **Review & Select Schools (Step 3):**
   - Check the status banner to confirm all 14 expected columns were found.
   - Review the preview table to verify each school's contacts, email schedule dates, teacher blurb dates, due date, bulleted incentives, and links.
   - Use the checkboxes to include all schools or only specific rows, then click **Generate Documents**.
3. **Export Generated Packages (Step 4):**
   - Click **Download All (.zip)** to get `KHC_Communications_Output.zip` with a subfolder per school, **Save Directly to Output Folder** to write folders straight to disk, or download individual school archives/files from the list.

---

## Excel Columns & Template Placeholders

The first worksheet of the uploaded `.xlsx` file is read automatically (rows with a blank `School Name` are skipped). Column headers are trimmed and mapped to Word placeholders as follows:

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

### Hyperlink Placeholders in Word Templates

To create clickable links whose underlying URL updates per school, set the hyperlink target URL in your Word template to one of these placeholder addresses:

- `https://replace-me` → Replaced with the school's **Friendly URL**
- `https://replace-google-folder` → Replaced with the school's **Google Drive Folder Link**

---

## Expected Word Templates & Filename Rules

The checklist tracks the 8 standard KHC templates below (additional `.docx` templates can also be uploaded and will be merged alongside them):

| Template Filename | Date Column Used for `Mth00` / `Mon00` | Example Output Filename |
| :--- | :--- | :--- |
| `SCHOOL - Email 1 - Mth00.docx` | `Save the Date` | `Oak Elementary - Email 1 - Jan27.docx` |
| `SCHOOL - Email 2 - Mth00.docx` | `Kickoff Date` | `Oak Elementary - Email 2 - Feb03.docx` |
| `SCHOOL - Email 3 - Mth00.docx` | `Mid Event` | `Oak Elementary - Email 3 - Feb10.docx` |
| `SCHOOL - Email 4 - Mth00.docx` | `Last Chance` | `Oak Elementary - Email 4 - Feb17.docx` |
| `SCHOOL - Staff Email - Mon00.docx` | `Save the Date` | `Oak Elementary - Staff Email - Jan27.docx` |
| `SCHOOL - Kickoff Reminder.docx` | *(None)* | `Oak Elementary - Kickoff Reminder.docx` |
| `SCHOOL - FY27 Social Media.docx` | *(None)* | `Oak Elementary - FY27 Social Media.docx` |
| `SCHOOL - FY27 Communication Plan.docx` | *(None)* | `Oak Elementary - FY27 Communication Plan.docx` |

---

## Project Structure

- `index.html` — Single-page application layout, upload dropzones, preview table, and local script references.
- `app.js` — Excel ingestion, date/incentive formatters, OpenXML `.docx` text & hyperlink merge engine, ZIP builder, and File System Access API export.
- `styles.css` — Responsive UI styling and status indicators.
- `vendor/` — Locally bundled `xlsx.full.min.js` (v0.18.5) and `jszip.min.js` (v3.10.1) for offline execution.
- `LICENSE` — Apache License 2.0.

## License

Licensed under the [Apache License, Version 2.0](LICENSE).
