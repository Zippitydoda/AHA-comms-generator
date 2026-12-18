# Outlook Drafting & Delay-Send Setup Guide (Power Automate + New Outlook)

This guide sets up **two Standard-license Microsoft Power Automate cloud flows** that pair with **KHC Communication Merge Studio (Step 4B)** so you can generate rich HTML Outlook drafts (with inline flyer images and merged links) and schedule **server-side Delay Send in Exchange Online / New Outlook**.

> **Zero IT Admin Approval Needed:** Both flows use only **Standard** Microsoft 365 connectors (`OneDrive for Business` and `Office 365 Outlook → Send an HTTP request`), running under your existing Microsoft 365 work account—no Azure AD / Entra ID app registration required.

---

## 1. OneDrive Folder Layout

Create a top-level folder named `KHC-Outlook-Queue` in your OneDrive for Business with these subfolders (or pick `KHC-Outlook-Queue` in Step 4B's **Save Queue to OneDrive Folder** button and Studio will auto-create them):

```text
OneDrive/
└── KHC-Outlook-Queue/
    ├── Queue/           ← Studio writes per-email .json files here
    ├── Drafts-Pending/  ← Flow 1 writes receipts ({ messageId, scheduledSendUtc, ... }) for Draft mode
    ├── Scheduled/       ← Completed auto-scheduled or Flow-2-scheduled items
    ├── Processed/       ← Original .json archive after Draft mode succeeds
    ├── Skipped/         ← Drafts you deleted in Outlook before running Flow 2
    └── Failed/          ← Any item that errored (for inspection/retry)
```

---

## 2. Why Two Modes? (New Outlook Delay-Send Quirk)

In **Exchange Online / New Outlook for Windows / Outlook on the web**:
- Calling `POST /me/messages` with `PidTagDeferredSendTime` (`SystemTime 0x3FEF`, UTC ISO-8601) followed by `POST /me/messages/{id}/send` schedules server-side delivery in Exchange Online even when Outlook and your PC are off.
- **However**, if you open an API-created draft inside New Outlook and click **Send** manually, New Outlook clears raw `0x3FEF` and sends immediately.
- **Draft-First Mode (recommended)** solves this: Flow 1 creates the draft in your Outlook **Drafts** folder and writes a small receipt to `Drafts-Pending/`. Review or edit your drafts freely inside New Outlook; when ready, click **Flow 2 (`KHC - Schedule Reviewed Drafts`)** to `PATCH` `SystemTime 0x3FEF` back onto your edited drafts and call `/send` on Exchange Online.

---

## 3. Copy-Paste JSON Schemas (for Power Automate `Parse JSON`)

### Flow 1 Schema (`Queue/*.json`)

```json
{
  "type": "object",
  "properties": {
    "schemaVersion": { "type": "integer" },
    "id": { "type": "string" },
    "mode": { "type": "string" },
    "schoolName": { "type": "string" },
    "templateName": { "type": "string" },
    "dateColumn": { "type": "string" },
    "scheduledSendUtc": { "type": ["string", "null"] },
    "scheduledSendLocal": { "type": "string" },
    "graphMessage": {
      "type": "object",
      "properties": {
        "subject": { "type": "string" },
        "body": {
          "type": "object",
          "properties": {
            "contentType": { "type": "string" },
            "content": { "type": "string" }
          }
        },
        "toRecipients": { "type": "array" },
        "ccRecipients": { "type": "array" },
        "singleValueExtendedProperties": { "type": "array" }
      }
    },
    "inlineAttachments": {
      "type": "array",
      "items": {
        "type": "object",
        "properties": {
          "@odata.type": { "type": "string" },
          "name": { "type": "string" },
          "contentType": { "type": "string" },
          "contentId": { "type": "string" },
          "isInline": { "type": "boolean" },
          "contentBytes": { "type": "string" }
        }
      }
    }
  }
}
```

### Flow 2 Receipt Schema (`Drafts-Pending/*.json`)

```json
{
  "type": "object",
  "properties": {
    "messageId": { "type": "string" },
    "scheduledSendUtc": { "type": ["string", "null"] },
    "scheduledSendLocal": { "type": "string" },
    "schoolName": { "type": "string" },
    "templateName": { "type": "string" },
    "subject": { "type": "string" }
  }
}
```

---

## 4. Flow 1: `KHC - Process Outlook Queue`

Create an **Automated cloud flow**:

1. **Trigger:** `OneDrive for Business` → **When a file is created (properties only)** *(or `When a file is created`)*
   - **Folder:** `/KHC-Outlook-Queue/Queue`
   - **Infer Content Type:** `No`
   *(If using properties-only, add **Get file content** right after.)*
2. **Data Operation → Parse JSON** *(name this action `Parse_JSON`)*
   - **Content:** File content from step 1 (`json(string(body('Get_file_content')))` if needed).
   - **Schema:** Paste the **Flow 1 Schema** above.
3. **Scope (Main Work)** — add these actions inside a `Scope`:
   1. **Create Draft:** `Office 365 Outlook` → **Send an HTTP request** *(name: `Create_Draft`)*
      - **Method:** `POST`
      - **URI:** `https://graph.microsoft.com/v1.0/me/messages`
      - **Body:** `@{body('Parse_JSON')?['graphMessage']}`
   2. **Attach Inline Images:** `Control` → **Apply to each** over `@{body('Parse_JSON')?['inlineAttachments']}`
      - Inside loop: `Office 365 Outlook` → **Send an HTTP request**
        - **Method:** `POST`
        - **URI:** `https://graph.microsoft.com/v1.0/me/messages/@{body('Create_Draft')?['id']}/attachments`
        - **Body:** `@{items('Apply_to_each')}`
      *(Looping avoids Graph's 3 MB single-request attachment cap when templates contain flyer PNGs or multiple social graphics.)*
   3. **Condition:** `@{body('Parse_JSON')?['mode']}` **is equal to** `schedule`
      - **If Yes (`schedule` mode):**
        1. `Office 365 Outlook` → **Send an HTTP request**:
           - **Method:** `POST`
           - **URI:** `https://graph.microsoft.com/v1.0/me/messages/@{body('Create_Draft')?['id']}/send`
        2. `OneDrive for Business` → **Move or rename a file** to `/KHC-Outlook-Queue/Scheduled/@{triggerOutputs()?['headers']?['x-ms-file-name']}` (Overwrite: `Yes`).
      - **If No (`draft` mode):**
        1. `OneDrive for Business` → **Create file** in `/KHC-Outlook-Queue/Drafts-Pending`:
           - **File Name:** `@{body('Parse_JSON')?['id']}.json`
           - **File Content:**
             ```json
             {
               "messageId": "@{body('Create_Draft')?['id']}",
               "scheduledSendUtc": "@{body('Parse_JSON')?['scheduledSendUtc']}",
               "scheduledSendLocal": "@{body('Parse_JSON')?['scheduledSendLocal']}",
               "schoolName": "@{body('Parse_JSON')?['schoolName']}",
               "templateName": "@{body('Parse_JSON')?['templateName']}",
               "subject": "@{body('Parse_JSON')?['graphMessage']?['subject']}"
             }
             ```
        2. `OneDrive for Business` → **Move or rename a file** to `/KHC-Outlook-Queue/Processed/@{triggerOutputs()?['headers']?['x-ms-file-name']}` (Overwrite: `Yes`).
4. **Error Scope (`Configure run after` → `has failed`, `has timed out`):**
   - `OneDrive for Business` → **Move or rename a file** to `/KHC-Outlook-Queue/Failed/@{triggerOutputs()?['headers']?['x-ms-file-name']}` (Overwrite: `Yes`).

---

## 5. Flow 2: `KHC - Schedule Reviewed Drafts`

Create an **Instant cloud flow** (**Manually trigger a flow**):

1. **Trigger:** `Manually trigger a flow`.
2. **OneDrive for Business → List files in folder:** `/KHC-Outlook-Queue/Drafts-Pending`.
3. **Apply to each** over `value`:
   1. `OneDrive for Business` → **Get file content** using `@{items('Apply_to_each')?['Id']}`.
   2. `Parse JSON` *(name: `Parse_Receipt`)* using the **Flow 2 Receipt Schema** above.
   3. **Scope (Schedule Draft)**:
      - **Condition:** `@{empty(body('Parse_Receipt')?['scheduledSendUtc'])}` **is equal to** `false`
        - **If Yes:**
          1. `Office 365 Outlook` → **Send an HTTP request** (`PATCH`):
             - **Method:** `PATCH`
             - **URI:** `https://graph.microsoft.com/v1.0/me/messages/@{body('Parse_Receipt')?['messageId']}`
             - **Body:**
               ```json
               {
                 "singleValueExtendedProperties": [
                   {
                     "id": "SystemTime 0x3FEF",
                     "value": "@{body('Parse_Receipt')?['scheduledSendUtc']}"
                   }
                 ]
               }
               ```
          2. `Office 365 Outlook` → **Send an HTTP request** (`POST`):
             - **Method:** `POST`
             - **URI:** `https://graph.microsoft.com/v1.0/me/messages/@{body('Parse_Receipt')?['messageId']}/send`
        - **If No** *(undated draft)*: leave in `Drafts-Pending/` or send without `PATCH` if desired.
      - On success: `OneDrive for Business` → **Move or rename a file** to `/KHC-Outlook-Queue/Scheduled/@{items('Apply_to_each')?['Name']}` (Overwrite: `Yes`).
   4. **Error Scope (`Configure run after` → `has failed`):**
      - If you deleted a draft in Outlook during review (Graph returns HTTP `404`), move the receipt file to `/KHC-Outlook-Queue/Skipped/@{items('Apply_to_each')?['Name']}` so future runs stay clean.

---

## 6. Offline / No-Power-Automate Fallback (`.eml` Export)

If you prefer not to configure Power Automate, click **Export .eml Drafts (.zip)** in Step 4B:
- Opens any `*.eml` file (`X-Unsent: 1`) directly in Classic Outlook / compatible mail clients with recipients, subject, HTML body, and inline flyer images pre-populated.
- Includes `Schedule_Manifest.csv` listing each email's school, recipient(s), subject, local send time, and UTC timestamp for reference.
