# Attendance Logger Google Apps Script

## Overview

This repository contains a **Google Apps Script** that provides a simple API for logging participant attendance in a Google Spreadsheet. It supports:

- **POST** requests to record a participant's "IN" or "OUT" status.
- **GET** requests to retrieve a list of participants currently marked as **OUT**.

The script is intended to be deployed as a **Web App** and can be called from any client (e.g., a mobile QR‑code scanner, a web front‑end, or a server‑side integration).

---

## Setup

1. **Create a Google Spreadsheet** with two sheets named `participants` and `logs`.
   - `participants` should have the following columns (starting from column A):
     1. **Sheet ID** – Unique identifier for each participant.
     2. **Name**
     3. **Team**
     4. **Status** – Either `IN` or `OUT`.
     5. **Timestamp** – Last update time.
   - `logs` will be automatically populated with attendance entries.

2. **Open the Apps Script editor** for the spreadsheet (Extensions → Apps Script).

3. **Paste the script** below into the editor and replace `spreadsheet_ID` with the ID of your spreadsheet (the part after `/d/` in the URL).

---

## Deployment

1. Click **Deploy → New deployment**.
2. Choose **Web app** as the deployment type.
3. Set **Execute as** to `Me` and **Who has access** to `Anyone` (or `Anyone with the link` if you prefer).
4. Click **Deploy** and copy the **Web app URL** – this is the endpoint you will call from your client.

---

## API Endpoints

### `POST` – Log attendance

- **URL**: `<Web‑App‑URL>`
- **Headers**: `Content-Type: application/json`
- **Body** (JSON):
  ```json
  {
    "id": "<participant_sheet_id>",
    "name": "<participant_name>",
    "team": "<team_name>",
    "action": "IN" | "OUT"
  }
  ```
- **Responses** (plain text):
  - `Logged` – entry successfully recorded.
  - `Invalid request payload`, `Missing participant data`, `Invalid action`, `ID not found`, `Duplicate action ignored`, etc.

### `GET` – List participants currently **OUT**

- **URL**: `<Web‑App‑URL>` (no query parameters needed)
- **Response** (JSON array):
  ```json
  [
    {"name": "Alice", "team": "Team A"},
    {"name": "Bob", "team": "Team B"}
  ]
  ```

---

## Script

```javascript
const SPREADSHEET_ID = "spreadsheet_ID";

function getSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function doPost(e) {

  const lock = LockService.getScriptLock();

  try {

    lock.waitLock(5000); // prevent simultaneous writes

    if (!e || !e.postData || !e.postData.contents) {
      return response("Invalid request payload");
    }

    const data = JSON.parse(e.postData.contents);

    const id = (data.id || "").toString().trim();
    const name = (data.name || "").toString().trim();
    const team = (data.team || "").toString().trim();
    const action = (data.action || "").toString().trim().toUpperCase();

    if (!id || !name || !team) {
      return response("Missing participant data");
    }

    if (action !== "IN" && action !== "OUT") {
      return response("Invalid action");
    }

    const ss = getSpreadsheet();

    const participants = ss.getSheetByName("participants");
    const logs = ss.getSheetByName("logs");

    if (!participants) {
      return response("participants sheet missing");
    }

    if (!logs) {
      return response("logs sheet missing");
    }

    const rows = participants.getDataRange().getValues();

    let rowIndex = -1;

    for (let i = 1; i < rows.length; i++) {

      const sheetID = rows[i][0].toString().trim();

      if (sheetID === id) {
        rowIndex = i + 1;
        break;
      }

    }

    if (rowIndex === -1) {
      return response("ID not found");
    }

    const currentStatus = participants.getRange(rowIndex, 4).getValue();

    if (currentStatus === action) {
      return response("Duplicate action ignored");
    }

    const now = new Date();

    participants.getRange(rowIndex, 4).setValue(action);
    participants.getRange(rowIndex, 5).setValue(now);

    logs.appendRow([
      now,
      id,
      name,
      team,
      action
    ]);

    return response("Logged");

  }

  catch (err) {

    return response("Server error: " + err.message);

  }

  finally {

    lock.releaseLock();

  }

}

function doGet() {

  try {

    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName("participants");

    if (!sheet) {
      return response("participants sheet missing");
    }

    const rows = sheet.getDataRange().getValues();

    let outList = [];

    for (let i = 1; i < rows.length; i++) {

      if (rows[i][3] === "OUT") {

        outList.push({
          name: rows[i][1],
          team: rows[i][2]
        });

      }

    }

    return ContentService
      .createTextOutput(JSON.stringify(outList))
      .setMimeType(ContentService.MimeType.JSON);

  }

  catch (err) {

    return response("Server error: " + err.message);

  }

}

function response(msg) {

  return ContentService
    .createTextOutput(msg)
    .setMimeType(ContentService.MimeType.TEXT);

}
```

---

## License

This script is provided **as‑is** under the MIT License. Feel free to modify and adapt it to your needs.
